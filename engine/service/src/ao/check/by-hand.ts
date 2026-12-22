// What a person changed by hand in a document between two versions of it, a line each, and which of it a third version,
// made after, has not: where that says again what the first said, or not what the second brought.
import { increasing } from "../../core/compare/align.ts";
import { excerpts } from "../../folder/results/excerpts.ts";
import { columnName, type Cell, type Line, type LinePairs, type Lines, type Part } from "./lines.ts";
import { paired } from "./pairs.ts";
import { cut, thingSaid, type Finding, type Thing, type ThingKind } from "./things.ts";

/** What of a part or a line a change is of, as it was and as it became by hand; null for what was not there. */
type Change =
  | { readonly k: "part"; readonly was: Part | null; readonly now: Part | null }
  | { readonly k: "line"; readonly part: Part; readonly was: Line | null; readonly now: Line | null; readonly after: Line | null }
  | { readonly k: "column"; readonly part: Part; readonly col: number; readonly cells: readonly Cell[]; readonly head: string; readonly gone: boolean }
  | { readonly k: "cell"; readonly part: Part; readonly row: Line; readonly col: number; readonly was: Cell | null; readonly now: Cell | null }
  /** Lines by their words, or whole parts, that stand elsewhere: all of them in the order they had, and in the one they have. */
  | { readonly k: "order"; readonly at: string; readonly what: string; readonly moved: number; readonly was: readonly (string | Part)[]; readonly now: readonly (string | Part)[] }
  | { readonly k: "thing"; readonly thing: Thing; readonly gone: boolean };

const QUOTE = 90;
const quoted = (t: string): string => `"${cut(t, QUOTE)}"`;

/** Things no line of the text tells of; others, as a bookmark or a width, another program puts in and leaves out as it saves. */
const TOLD: ReadonlySet<ThingKind> = new Set([
  ...(["chart", "picture", "diagram", "object", "equation", "video", "watermark", "pivot table", "signature", "attachment"] as const),
  ...(["comment", "note", "tracked change", "text box", "drop-down", "macros"] as const),
]);

/** Cells that make a column one that was put in or taken out, and no cell or two. */
const COLUMN = 2;

/** The columns of a sheet put in or taken out: those of `lines` that stand under none of the other version's. */
function columnsOf(part: Part, on: readonly Line[], known: (col: number) => boolean, gone: boolean): Change[] {
  if (on.every((l) => l.row === null)) return [];
  const by = new Map<number, { cells: Cell[]; head: string }>();
  for (const l of on)
    for (const [col, c] of l.cells ?? []) {
      if (known(col)) continue;
      const has = by.get(col) ?? { cells: [], head: "" };
      has.cells.push(c);
      if (has.head === "") has.head = l.heads.get(col) ?? (/\p{L}/u.test(c.shown) ? c.shown : "");
      by.set(col, has);
    }
  return [...by].flatMap(([col, { cells, head }]): Change[] => (cells.length < COLUMN ? [] : [{ k: "column", part, col, cells, head, gone }]));
}

/** A formula less which cells it reads, which move with the rows and columns that they stand in. */
const shapeOf = (formula: string): string => formula.replace(/\$?\b[A-Z]{1,3}\$?\d{1,7}\b/gu, "@");
const sameShape = (a: Cell | null | undefined, b: Cell | null | undefined): boolean => a?.formula != null && b?.formula != null && shapeOf(a.formula) === shapeOf(b.formula);

/** `shifted`: whether rows or columns of the file stand elsewhere, so that a formula that reads other cells may be as it was. */
function inRow(part: Part, was: Line, now: Line, { column }: LinePairs, shifted: boolean, left: ReadonlySet<number>, put: ReadonlySet<number>): Change[] {
  const [a, b] = [was.cells ?? new Map<number, Cell>(), now.cells ?? new Map<number, Cell>()];
  const seen = new Set<number>();
  const olds = [...a].flatMap(([col, c]): Change[] => {
    const to = column(col);
    if (to === undefined || left.has(col)) return [];
    seen.add(to);
    const is = b.get(to);
    return is?.key === c.key || (is === undefined && c.key === "") || (shifted && sameShape(c, is)) ? [] : [{ k: "cell", part, row: now, col: to, was: c.key === "" ? null : c, now: is === undefined || is.key === "" ? null : is }];
  });
  const news = [...b].flatMap(([col, c]): Change[] => (seen.has(col) || put.has(col) || c.key === "" ? [] : [{ k: "cell", part, row: now, col, was: null, now: c }]));
  return [...olds, ...news];
}

/** Things in one order, each with its place in another: how many of them stand out of it. */
const astray = (places: readonly number[]): number => places.length - increasing(places.map((p, k) => [k, p] as const)).length;

/** What stands elsewhere than it did: the same things in the order they had and in the one they have. */
function orderOf<T extends string | Part>(at: string, what: string, was: readonly T[], now: readonly T[]): Change[] {
  const place = new Map(now.map((t, k) => [t, k] as const));
  const both = was.filter((t) => place.has(t));
  const [moved, stood] = [astray(both.map((t) => place.get(t) ?? 0)), new Set(both)];
  return moved === 0 ? [] : [{ k: "order", at, what, moved, was: both, now: now.filter((t) => stood.has(t)) }];
}
/** The lines of a part no other line of it reads like, by their words. */
const alone = (ls: readonly Line[]): ReadonlyMap<string, Line> =>
  new Map([...Map.groupBy(ls, (l) => l.text)].flatMap(([t, [l, ...more]]) => (l === undefined || more.length > 0 ? [] : [[t, l] as const])));

/** The pairs with each line that stands elsewhere now word for word as itself: a list somebody sorted. */
function withMoved(part: Part, was: Part, { to, column }: LinePairs): LinePairs {
  const [olds, news] = [alone(was.lines), alone(part.lines)];
  const moved = new Map([...olds].flatMap(([t, o]) => (news.has(t) && to.get(o) !== news.get(t) ? [[o, news.get(t) ?? o] as const] : [])));
  const taken = new Set(moved.values());
  if (moved.size === 0) return { column, to };
  const kept = new Map([...[...to].filter(([o, n]) => !taken.has(n) && !moved.has(o)), ...moved]);
  const known = new Set(kept.values());
  // Those that stood beside them are known by their words among what is left.
  const rest = paired(was.lines.filter((l) => !kept.has(l)), part.lines.filter((l) => !known.has(l)), (l) => l.text);
  return { column, to: new Map([...kept, ...rest.to]) };
}

/** Whether a line that stays stands elsewhere than it did, or a column does. */
function shiftedIn({ to, column }: LinePairs): boolean {
  return [...to].some(([o, n]) => o.row !== n.row || [...(o.cells?.keys() ?? [])].some((c) => column(c) !== c));
}

function inPart(part: Part, was: Part, pairs: LinePairs, shifted: boolean): Change[] {
  const back = new Map([...pairs.to].map(([o, n]) => [n, o] as const));
  const stood = new Set([...back.values()].flatMap((l) => [...(l.cells?.keys() ?? [])]));
  const stand = new Set([...stood].flatMap((c) => pairs.column(c) ?? []));
  const sheet = part.lines.some((l) => l.row !== null);
  const gone = sheet ? columnsOf(was, [...back.values()], (c) => pairs.column(c) !== undefined, true) : [];
  const put = sheet ? columnsOf(part, [...back.keys()], (c) => stand.has(c), false) : [];
  const [left, news] = [gone, put].map((cs) => new Set(cs.flatMap((c) => (c.k === "column" ? [c.col] : []))));
  const now = part.lines.flatMap((n, k): Change[] => {
    const o = back.get(n);
    if (o === undefined) return [{ k: "line", part, was: null, now: n, after: part.lines[k - 1] ?? null }];
    if (o.text === n.text && n.row === null) return [];
    // Rows of as many cells are told cell by cell.
    if (o.cells !== null && n.cells !== null && (n.row !== null || o.cells.size === n.cells.size)) return inRow(part, o, n, pairs, shifted, left ?? new Set(), news ?? new Set());
    return [{ k: "line", part, was: o, now: n, after: null }];
  });
  const order = [true, false].flatMap((isRow) => {
    const [olds, news] = [was, part].map((p) => [...alone(p.lines.filter((l) => (l.cells !== null) === isRow)).keys()]);
    return orderOf(part.name, isRow ? "row" : "line", olds ?? [], news ?? []);
  });
  return [...now, ...put, ...gone, ...order, ...was.lines.filter((o) => !pairs.to.has(o)).map((o): Change => ({ k: "line", part, was: o, now: null, after: null }))];
}

function changesOf<R>(kind: Lines<R>, a: R, b: R): Change[] {
  const [olds, news] = [kind.parts(a), kind.parts(b)];
  const same = kind.same(a, b);
  const old = new Map(olds.flatMap((p) => (same.has(p.of) ? [[same.get(p.of), p] as const] : [])));
  const both = news.map((now) => {
    const was = old.get(now.of);
    return { now, stood: was === undefined ? null : { was, pairs: withMoved(now, was, kind.pairs(was, now)) } };
  });
  const shifted = both.some(({ stood }) => stood !== null && shiftedIn(stood.pairs));
  const words = both.flatMap(({ now, stood }): Change[] => (stood === null ? [{ k: "part", was: null, now }] : inPart(now, stood.was, stood.pairs, shifted)));
  const gone = olds.filter((p) => !same.has(p.of)).map((p): Change => ({ k: "part", was: p, now: null }));
  const told = [...olds, ...news].flatMap((p) => p.lines.map((l) => l.text)).join(" ");
  const things = (from: R, to: R, isGone: boolean): Change[] =>
    kind.gone(from, to).filter((t) => TOLD.has(t.kind) && (t.words === "" || !told.includes(t.words.replace(/\s+/gu, " ").trim()) || t.kind === "comment" || t.kind === "note")).map((thing) => ({ k: "thing", thing, gone: isGone }));
  const stood = olds.flatMap((p) => news.filter((n) => n.of === same.get(p.of)));
  const places = orderOf("the file", kind.part, stood, news);
  return [...words, ...gone, ...places, ...things(b, a, false), ...things(a, b, true)];
}

/** What a row is about: its first cell with words that is not the one told of. */
function labelOf(row: Line, col: number): string {
  for (const [k, c] of row.cells ?? []) if (k !== col && c.formula === null && /\p{L}/u.test(c.shown)) return c.shown;
  return "";
}
const isForm = (row: Line): boolean => row.row === null && row.heads.size === 0 && row.cells?.size === 2;
/** "Amount of "Terrace"", 'C7 ("Terrace", Amount)'. */
function cellName(row: Line, col: number, at: string): string {
  const [label, head] = [labelOf(row, col), row.heads.get(col) ?? ""];
  if (isForm(row)) return quoted(label);
  const about = [...(label === "" ? [] : [quoted(label)]), ...(head === "" || head === label ? [] : [cut(head, 40)])].join(", ");
  if (at !== "") return about === "" ? at : `${at} (${about})`;
  return about === "" ? "a cell of a table" : `row ${about}`;
}
const shows = (c: Cell): string => {
  if (c.formula === null) return /\p{L}/u.test(c.shown) ? quoted(c.shown) : cut(c.shown, QUOTE);
  return c.formula === c.shown ? cut(c.formula, QUOTE) : `${cut(c.shown, QUOTE)} (${cut(c.formula, QUOTE)})`;
};

/** Short enough to be shown whole. */
const WHOLE = 60;
function wordsSaid(was: Line, now: Line): string {
  if (was.text.length <= WHOLE && now.text.length <= WHOLE) return `${quoted(was.text)} is now ${quoted(now.text)}`;
  const changes = excerpts(was.text, now.text)
    .map((e) => (e.was === "" ? `${quoted(e.now)} is new` : e.now === "" ? `${quoted(e.was)} is gone` : `${quoted(e.was)} is now ${quoted(e.now)}`))
    .join("; ");
  return `in "${cut(was.text, 40)}" ${changes}`;
}

/** A part, or the notes of a slide. */
const partOf = (part: Part, line: Line | null): string => (line?.noted === true ? `the notes of ${part.name}` : part.name);

function said(c: Change): string {
  switch (c.k) {
    case "part":
      return c.now === null ? `${c.was?.name ?? ""} is gone` : `${c.now.name} is new`;
    case "line": {
      const row = (c.now ?? c.was)?.cells === null ? "" : "the row ";
      const at = c.now?.row === null || c.now === null ? "" : ` in row ${c.now.row}`;
      if (c.was === null) return `${partOf(c.part, c.now)}: ${row}${quoted(c.now?.said ?? "")} is new${at}${c.after === null || at !== "" || c.after.noted !== c.now?.noted ? "" : `, after "${cut(c.after.text, 40)}"`}`;
      return `${partOf(c.part, c.was)}: ${c.now === null ? `${row}${quoted(c.was.said)} is gone` : wordsSaid(c.was, c.now)}`;
    }
    case "column":
      return `${c.part.name}: the column ${columnName(c.col)}${c.head === "" ? "" : ` (${quoted(c.head)})`} is ${c.gone ? "gone" : "new"}`;
    case "cell": {
      const name = `${c.part.name}: ${cellName(c.row, c.col, c.now?.at ?? c.was?.at ?? "")}`;
      if (c.was === null) return `${name}: ${c.now === null ? "" : shows(c.now)} is new`;
      if (c.now === null) return `${name}: ${shows(c.was)} is gone`;
      return `${name}: ${shows(c.was)} is now ${shows(c.now)}`;
    }
    case "order":
      return `${c.at}: ${c.moved === 1 ? `a ${c.what} was moved` : `the ${c.what}s stand in another order`}`;
    case "thing":
      return `${thingSaid(c.thing)} is ${c.gone ? "gone" : "new"}`;
  }
}

/** What `b` says and holds otherwise than `a`, a line each; none where a reader sees no difference. */
export const changedByHand = <R>(kind: Lines<R>, a: R, b: R): string[] => [...new Set(changesOf(kind, a, b).map(said))];

const WORD = /\p{L}+|\p{N}+(?:[.,:/]\p{N}+)*/gu;
const tokens = (t: string): string[] => t.toLowerCase().match(WORD) ?? [];
/** The words of `a` that `b` has not, each as often as it is missing. */
function less(a: readonly string[], b: readonly string[]): string[] {
  const left = new Map<string, number>();
  for (const t of b) left.set(t, (left.get(t) ?? 0) + 1);
  return a.filter((t) => {
    const n = left.get(t) ?? 0;
    if (n > 0) left.set(t, n - 1);
    return n === 0;
  });
}
const HALF = 0.5;
/** Whether a text has what a change by hand brought: each figure of it, and of its words more than half; and not again what it took. */
function keeps(text: string, was: string, now: string): boolean {
  const [has, a, b] = [tokens(text), tokens(was), tokens(now)];
  const [brought, taken] = [less(b, a), less(a, b)];
  const missing = less(brought, has);
  const back = taken.length - less(taken, less(has, less(b, brought))).length;
  if (missing.some((t) => /\p{N}/u.test(t)) || missing.length > brought.length * HALF) return false;
  return brought.length > 0 || back <= taken.length * HALF;
}

/** The last version, by what is looked for in it. */
class Last<R> {
  readonly #kind: Lines<R>;
  readonly #same: ReadonlyMap<unknown, unknown>;
  readonly #parts: ReadonlyMap<unknown, Part>;
  readonly #pairs = new Map<Part, LinePairs>();
  readonly #count = new Map<string, number>();
  readonly #place: ReadonlyMap<string, number>;
  readonly #order: readonly unknown[];
  readonly #text: string;

  constructor(kind: Lines<R>, b: R, c: R) {
    const parts = kind.parts(c);
    this.#kind = kind;
    this.#same = kind.same(b, c);
    this.#parts = new Map(parts.map((p) => [p.of, p]));
    for (const l of parts.flatMap((p) => p.lines)) this.#count.set(l.text, this.often(l.text) + 1);
    this.#place = new Map(parts.flatMap((p) => p.lines).map((l, k) => [l.text, k] as const));
    this.#order = parts.map((p) => p.of);
    this.#text = parts.flatMap((p) => p.lines.map((l) => l.text)).join(" ");
  }

  often(text: string): number {
    return this.#count.get(text) ?? 0;
  }
  holds(text: string): boolean {
    return this.often(text) > 0 || this.#text.includes(text);
  }
  /** Where a line, by its words, or a part of `b` stands in it; -1 for nowhere. */
  place(what: string | Part): number {
    return typeof what === "string" ? (this.#place.get(what) ?? -1) : this.#order.indexOf(this.#same.get(what.of));
  }
  /** What `part` is in it. */
  part(part: Part): Part | undefined {
    return this.#parts.get(this.#same.get(part.of));
  }
  pairs(part: Part): LinePairs | null {
    const now = this.part(part);
    if (now === undefined) return null;
    const had = this.#pairs.get(part) ?? withMoved(now, part, this.#kind.pairs(part, now));
    this.#pairs.set(part, had);
    return had;
  }
}

const shareIn = (lines: readonly Line[], holds: (text: string) => boolean): number => (lines.length === 0 ? 1 : lines.filter((l) => holds(l.text)).length / lines.length);

/** What the last version has in place of a change by hand; none where that stands. `often`: how often `b` has a line. */
function lost<R>(c: Change, last: Last<R>, often: (text: string) => number): string[] {
  const back = "which they took out, stands there again";
  switch (c.k) {
    case "part": {
      if (c.now === null) {
        const stands = c.was !== null && c.was.lines.length > 0 && shareIn(c.was.lines, (t) => last.often(t) > often(t)) > HALF;
        return stands ? [`${c.was?.name ?? ""}, ${back}`] : [];
      }
      const part = c.now;
      if (last.part(part) === undefined || shareIn(part.lines, (t) => last.holds(t)) < HALF) return ["all of it is not there"];
      return part.lines.flatMap((now) => lost({ k: "line", part, was: null, now, after: null }, last, often));
    }
    case "line": {
      if (c.now === null) return c.was !== null && last.often(c.was.text) > often(c.was.text) ? [`${quoted(c.was.said)}, ${back}`] : [];
      if (last.holds(c.now.text)) return [];
      const is = last.pairs(c.part)?.to.get(c.now);
      if (is !== undefined && keeps(is.text, c.was?.text ?? "", c.now.text)) return [];
      if (c.was === null || !last.holds(c.was.text)) return [`${quoted(c.now.said)} is not there`];
      const [was, now] = apart(c.was.text, c.now.text);
      return now === "" ? [`${quoted(was)}, ${back}`] : [`${quoted(now)} is ${was === "" ? "not there" : `${quoted(was)} again`}`];
    }
    case "column": {
      const pairs = last.pairs(c.part);
      if (c.gone || pairs === null) return [];
      const to = pairs.column(c.col);
      const stand = [...pairs.to].flatMap(([b, n]) => (b.cells?.has(c.col) === true ? [to !== undefined && n.cells?.get(to)?.key === b.cells.get(c.col)?.key] : []));
      return stand.length > 0 && stand.filter((x) => x).length >= stand.length * HALF ? [] : [`their column ${columnName(c.col)}${c.head === "" ? "" : ` (${quoted(c.head)})`} is not there`];
    }
    case "cell": {
      const pairs = last.pairs(c.part);
      const row = pairs?.to.get(c.row);
      const name = cellName(c.row, c.col, c.now?.at ?? c.was?.at ?? "");
      if (pairs === null || row === undefined) return last.holds(c.row.text) || c.now === null ? [] : [`${name}: ${shows(c.now)} is not there`];
      const to = pairs.column(c.col);
      const cell = to === undefined ? undefined : row.cells?.get(to);
      const is = cell === undefined || cell.key === "" ? null : cell;
      if (is?.key === c.now?.key || (is !== null && is.shown === c.now?.shown) || sameShape(is, c.now)) return [];
      if (c.now === null) return is?.key === c.was?.key ? [`${name}: ${is === null ? "" : shows(is)}, ${back}`] : [];
      if (is === null) return [`${name}: ${shows(c.now)} is not there`];
      // Words of a cell that go on from those a person typed.
      if (is.formula === null && c.now.formula === null && /\p{L}/u.test(c.now.shown) && keeps(is.shown, c.was?.shown ?? "", c.now.shown)) return [];
      return [`${name}: ${shows(c.now)} is ${shows(is)}${is.key === c.was?.key ? " again" : " now"}`];
    }
    case "order": {
      const [was, now] = [c.was, c.now].map((all) => astray(all.map((t) => last.place(t)).filter((p) => p >= 0)));
      return (was ?? 0) < (now ?? 0) ? [`the ${c.what}s stand in the old order again, and not in theirs`] : [];
    }
    case "thing":
      return [];
  }
}
/** The words a change took and brought, or both lines whole where they are short. */
function apart(was: string, now: string): readonly [string, string] {
  if (was.length <= WHOLE && now.length <= WHOLE) return [was, now];
  const each = excerpts(was, now);
  return [each.map((e) => e.was), each.map((e) => e.now)].map((ts) => ts.filter((t) => t !== "").join(" … ")) as [string, string];
}

/** Losses one line names of a part; the rest are counted. */
const NAMED = 5;

/** What a person changed by hand from `a` to `b` that `c` has not, a finding a part. */
export function lostByHand<R>(kind: Lines<R>, a: R, b: R, c: R): Finding[] {
  const last = new Last(kind, b, c);
  const counts = new Map<string, number>();
  for (const l of kind.parts(b).flatMap((p) => p.lines)) counts.set(l.text, (counts.get(l.text) ?? 0) + 1);
  const all = changesOf(kind, a, b).flatMap((change) => {
    const at = change.k === "part" ? (change.now ?? change.was)?.name ?? "" : change.k === "thing" ? change.thing.home : change.k === "order" ? change.at : change.part.name;
    return lost(change, last, (t) => counts.get(t) ?? 0).map((seen) => ({ at, seen }));
  });
  return [...Map.groupBy(all, (x) => x.at)].map(([at, each]): Finding => {
    const texts = [...new Set(each.map((x) => x.seen))];
    const more = texts.length - NAMED;
    return {
      ...{ key: `by hand ${at} ${texts.join("|")}`, at, rank: 1 },
      seen: `somebody else changed this after your last turn, and the file has it no more: ${texts.slice(0, NAMED).join("; ")}${more > 0 ? `; and ${more} more` : ""}`,
      fix: "Put it back, unless this request asked to change it",
    };
  });
}
