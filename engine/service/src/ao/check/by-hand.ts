// What a person changed by hand in a document between two versions of it, a line each, and which of it a third version,
// made after, has not: where that says again what the first said, or not what the second brought.
import { increasing } from "../../core/compare/align.ts";
import { excerpts } from "../../folder/results/excerpts.ts";
import { columnName, placeOf, type Cell, type Line, type LinePairs, type Lines, type Looks, type Part, type Placed } from "./lines.ts";
import { paired } from "./pairs.ts";
import { isPutIn, placesOfLines, placesOfThing, putInAndLost, takenOutAndBack } from "./put-in-lost.ts";
import { setBack, setOtherwise, setSaid } from "./set-otherwise.ts";
import { fateOf } from "./worded.ts";
import { cut, isNote, keyOf, listed, thingSaid, thingsSaid, type Finding, type Thing, type ThingKind } from "./things.ts";

/** What of a part or a line a change is of, as it was and as it became by hand; null for what was not there. */
type Change =
  | { readonly k: "part"; readonly was: Part | null; readonly now: Part | null }
  | { readonly k: "line"; readonly part: Part; readonly was: Line | null; readonly now: Line | null; readonly after: Line | null }
  | { readonly k: "column"; readonly part: Part; readonly col: number; readonly cells: readonly Cell[]; readonly head: string; readonly gone: boolean }
  | { readonly k: "cell"; readonly part: Part; readonly row: Line; readonly col: number; readonly was: Cell | null; readonly now: Cell | null }
  /** Lines by their words, or whole parts, that stand elsewhere: all of them in the order they had, and in the one they have. */
  | { readonly k: "order"; readonly at: string; readonly what: string; readonly moved: number; readonly was: readonly (string | Part)[]; readonly now: readonly (string | Part)[] }
  /** The same words, a cell or a column with another look: what shows it now, or did. */
  | { readonly k: "look"; readonly part: Part; readonly of: Line | Placed; readonly col: number | null; readonly at: string; readonly look: string; readonly words: string; readonly which: readonly number[]; readonly gone: boolean }
  /** A piece or a column that stands elsewhere or has another size. */
  | { readonly k: "placed"; readonly part: Part; readonly was: Placed; readonly now: Placed; readonly how: string }
  | { readonly k: "thing"; readonly thing: Thing; readonly gone: boolean };

const QUOTE = 90;
const quoted = (t: string): string => `"${cut(t, QUOTE)}"`;

/** Things no line of the text tells of; others, as a bookmark or a width, another program puts in and leaves out as it saves. */
const TOLD: ReadonlySet<ThingKind> = new Set([
  ...(["chart", "picture", "diagram", "object", "equation", "video", "watermark", "pivot table", "signature", "attachment"] as const),
  ...(["comment", "note", "tracked change", "text box", "drop-down", "input rule", "colour rule", "name", "macros"] as const),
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
export const sameShape = (a: Cell | null | undefined, b: Cell | null | undefined): boolean => a?.formula != null && b?.formula != null && shapeOf(a.formula) === shapeOf(b.formula);

/** `shifted`: whether rows or columns of the file stand elsewhere, so that a formula that reads other cells may be as it was. */
const HEX = /#([0-9A-F]{6})/iu;
/** How far two shades may part, over their three colours, that one program reckons otherwise than another. */
const SHADE = 30;
const SIZE = /^in ([\d.]+) pt$/u;
/** The share by which a program sets the size of letters that are to fit their box otherwise than another. */
const FITTED = 0.12;
/** Whether two looks are one: the same words, colours that no eye tells apart, or sizes about the same. */
function sameLook(a: string, b: string): boolean {
  if (a === b) return true;
  const [m, n] = [a, b].map((t) => Number(SIZE.exec(t)?.[1] ?? 0));
  if (m !== undefined && n !== undefined && m > 0 && n > 0) return Math.abs(m - n) <= m * FITTED;
  const [x = "", y = ""] = [a, b].map((t) => HEX.exec(t)?.[1] ?? "");
  if (x === "" || y === "" || a.replace(HEX, "") !== b.replace(HEX, "")) return false;
  return [0, 2, 4].reduce((sum, k) => sum + Math.abs(parseInt(x.slice(k, k + 2), 16) - parseInt(y.slice(k, k + 2), 16)), 0) <= SHADE;
}
const shown = (marks: readonly string[], look: string): boolean => marks.some((m) => sameLook(m, look));
/** What kind of look one is, of which a word has one at a time. */
const kindOf = (look: string): string => (SIZE.test(look) ? "size" : /^shown (?:as|like) /u.test(look) ? "shown" : look.replace(/#?\w+$/u, (t) => (t.startsWith("#") ? "#" : t)).replace(/^highlighted .*$/u, "highlighted"));
const sameWords = (a: Looks, b: Looks): boolean => a.length === b.length && a.every((w, i) => w.text === b[i]?.text);

/** What two looks of one thing have apart, by the words that show it: what they show now, else what they did. */
function looksApart(part: Part, of: Line | Placed, col: number | null, at: string, was: Looks, now: Looks): Change[] {
  if (!sameWords(was, now)) return [];
  const apart = now.flatMap(({ text, marks }, i) => {
    const old = was[i]?.marks ?? [];
    const put = marks.filter((m) => !shown(old, m)).map((look) => ({ look, gone: false, text, i }));
    const kinds = new Set(put.map((p) => kindOf(p.look)));
    return [...put, ...old.filter((m) => !shown(marks, m) && !kinds.has(kindOf(m))).map((look) => ({ look, gone: true, text, i }))];
  });
  return [...Map.groupBy(apart, (x) => `${x.gone} ${x.look}`).values()].flatMap((xs): Change[] => {
    const [x] = xs;
    return x === undefined ? [] : [{ k: "look", part, of, col, at, look: x.look, gone: x.gone, words: xs.map((y) => y.text).join(" "), which: xs.map((y) => y.i) }];
  });
}

/** How far a piece is moved, or its size changed, that a person sees, in points; and a column, whose width each program rounds. */
const [SEEN, WIDER] = [4, 0.15];
function movedBy(a: Placed, b: Placed): string | null {
  const by = a.box.map((n, k) => (b.box[k] ?? 0) - n);
  const [x = 0, y = 0, w = 0, h = 0] = by;
  if (a.turned !== b.turned) return "turned";
  if ((a.box[3] ?? 0) === 0 && (b.box[3] ?? 0) === 0) return Math.abs(w) >= Math.max(SEEN, (a.box[2] ?? 0) * WIDER) ? (w > 0 ? "wider" : "narrower") : null;
  if (Math.max(Math.abs(w), Math.abs(h)) >= SEEN) return w + h > 0 ? "larger" : "smaller";
  return Math.max(Math.abs(x), Math.abs(y)) >= SEEN ? "elsewhere" : null;
}

/** The pieces and columns that stay, by their own places and looks. */
function placedIn(part: Part, was: Part): Change[] {
  const old = new Map(was.placed.map((p) => [p.id, p] as const));
  return part.placed.flatMap((now): Change[] => {
    const o = old.get(now.id);
    if (o === undefined) return [];
    const how = movedBy(o, now);
    return [...(how === null ? [] : [{ k: "placed" as const, part, was: o, now, how }]), ...(o.words === now.words ? looksApart(part, now, null, now.said, o.looks, now.looks) : [])];
  });
}

function inRow(part: Part, was: Line, now: Line, { column }: LinePairs, shifted: boolean, left: ReadonlySet<number>, put: ReadonlySet<number>): Change[] {
  const [a, b] = [was.cells ?? new Map<number, Cell>(), now.cells ?? new Map<number, Cell>()];
  const seen = new Set<number>();
  const olds = [...a].flatMap(([col, c]): Change[] => {
    const to = column(col);
    if (to === undefined || left.has(col)) return [];
    seen.add(to);
    const is = b.get(to);
    if (is?.key === c.key) return looksApart(part, now, to, is.at, c.looks, is.looks);
    return (is === undefined && c.key === "") || (shifted && sameShape(c, is)) ? [] : [{ k: "cell", part, row: now, col: to, was: c.key === "" ? null : c, now: is === undefined || is.key === "" ? null : is }];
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
export function withMoved(part: Part, was: Part, pairs: LinePairs): LinePairs {
  const { to } = pairs;
  const [olds, news] = [alone(was.lines), alone(part.lines)];
  const moved = new Map([...olds].flatMap(([t, o]) => (news.has(t) && to.get(o) !== news.get(t) ? [[o, news.get(t) ?? o] as const] : [])));
  const taken = new Set(moved.values());
  if (moved.size === 0) return pairs;
  const kept = new Map([...[...to].filter(([o, n]) => !taken.has(n) && !moved.has(o)), ...moved]);
  const known = new Set(kept.values());
  // Those that stood beside them are known by their words among what is left.
  const rest = paired(was.lines.filter((l) => !kept.has(l)), part.lines.filter((l) => !known.has(l)), (l) => l.text);
  return { ...pairs, to: new Map([...kept, ...rest.to]) };
}

/** Whether a line that stays stands elsewhere than it did, or a column does. */
export function shiftedIn({ to, column }: LinePairs): boolean {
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
  const isChart = part.chart === true;
  // A chart's series is told of in its own line.
  if (isChart) for (const c of part.lines.flatMap((l) => [...(l.cells?.keys() ?? [])])) if (!stand.has(c)) news?.add(c);
  const now = part.lines.flatMap((n, k): Change[] => {
    const o = back.get(n);
    if (o === undefined) return [{ k: "line", part, was: null, now: n, after: isChart ? null : (part.lines[k - 1] ?? null) }];
    if ((o.text === n.text && n.row === null) || pairs.isSame?.(o) === true) return looksApart(part, n, null, "", o.looks, n.looks);
    // Rows of as many cells are told cell by cell.
    if (o.cells !== null && n.cells !== null && (n.row !== null || isChart || o.cells.size === n.cells.size || isForm(o) || isForm(n))) return inRow(part, o, n, pairs, shifted, left ?? new Set(), news ?? new Set());
    return [{ k: "line", part, was: o, now: n, after: null }];
  });
  const order = (part.turned !== was.turned ? [] : isChart ? [true] : [true, false]).flatMap((isRow) => {
    const [olds, news] = [was, part].map((p) => [...alone(p.lines.filter((l) => (l.cells !== null) === isRow)).keys()]);
    return orderOf(part.name, isRow ? "row" : "line", olds ?? [], news ?? []);
  });
  // A sheet's columns are laid side by side where they stand as they did.
  const placed = sheet && shiftedIn(pairs) ? [] : placedIn(part, was);
  return [...now, ...put, ...gone, ...order, ...placed, ...was.lines.filter((o) => !pairs.to.has(o)).map((o): Change => ({ k: "line", part, was: o, now: null, after: null }))];
}

/** `shifted`: whether rows or columns stand elsewhere, which other cells' formulas follow. */
function changesOf<R>(kind: Lines<R>, a: R, b: R): { readonly all: Change[]; readonly shifted: boolean } {
  const [olds, news] = [kind.parts(a), kind.parts(b)];
  const same = kind.same(a, b);
  const old = new Map(olds.flatMap((p) => (same.has(p.of) ? [[same.get(p.of), p] as const] : [])));
  const both = news.map((now) => {
    const was = old.get(now.of);
    return { now, stood: was === undefined ? null : { was, pairs: withMoved(now, was, kind.pairs(was, now)) } };
  });
  const shifted = both.some(({ stood }) => stood !== null && shiftedIn(stood.pairs));
  const words = both.flatMap(({ now, stood }): Change[] => (stood === null ? (now.chart === true ? [] : [{ k: "part", was: null, now }]) : inPart(now, stood.was, stood.pairs, shifted)));
  const gone = olds.filter((p) => !same.has(p.of) && p.chart !== true).map((p): Change => ({ k: "part", was: p, now: null }));
  const told = [...olds, ...news].filter((p) => p.chart !== true).flatMap((p) => p.lines.map((l) => l.text)).join(" ");
  const things = (from: R, to: R, isGone: boolean): Change[] =>
    kind.gone(from, to).filter((t) => TOLD.has(t.kind) && (t.words === "" || !told.includes(t.words.replace(/\s+/gu, " ").trim()) || t.kind === "comment" || t.kind === "note")).map((thing) => ({ k: "thing", thing, gone: isGone }));
  // A chart put in or taken out is a thing of its slide, its sheet or the text.
  const stood = olds.flatMap((p) => news.filter((n) => n.of === same.get(p.of) && n.chart !== true));
  const places = orderOf("the file", kind.part, stood, news);
  return { all: [...words, ...gone, ...places, ...things(b, a, false), ...things(a, b, true)], shifted };
}

/** What a row is about: its first cell with words that is not the one told of. */
export function labelOf(row: Line, col: number): string {
  for (const [k, c] of row.cells ?? []) if (k !== col && c.formula === null && /\p{L}/u.test(c.shown)) return c.shown;
  return "";
}
const isForm = (row: Line): boolean => row.row === null && row.heads.size === 0 && row.cells !== null && row.cells.size <= 2;
/** "Amount of "Terrace"", 'C7 ("Terrace", Amount)'. */
export function cellName(row: Line, col: number, at: string): string {
  const [label, head] = [labelOf(row, col), row.heads.get(col) ?? ""];
  if (isForm(row)) return quoted(label);
  const about = [...(label === "" ? [] : [quoted(label)]), ...(head === "" || head === label ? [] : [cut(head, 40)])].join(", ");
  if (at !== "") return about === "" ? at : `${at} (${about})`;
  return about === "" ? "a cell of a table" : `row ${about}`;
}
export const shows = (c: Cell): string => {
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

/** What shows a look: 'in "The fee for the …" "240 euros"', "C2 to C4", "column B". */
function shownBy(c: Extract<Change, { k: "look" }>): string {
  const line = "text" in c.of && c.col === null ? (c.words === c.of.said ? "" : `in "${cut(c.of.said, 40)}"`) : c.at;
  return [line, c.words === "" ? "" : `"${cut(c.words, 60)}"`].filter((t) => t !== "").join(" ");
}

type LookChange = Extract<Change, { k: "look" }>;
const isLook = (c: Change): c is LookChange => c.k === "look";
/** Cells named one by one; past this many they are counted. */
const CELLS = 4;
/** The looks of the same words, and then the cells with one look, each put together where the first of them stands. */
function together(all: readonly Change[]): Change[] {
  const merged = (key: (c: LookChange) => string, join: (cs: readonly LookChange[]) => LookChange) => (changes: readonly Change[]): Change[] =>
    [...Map.groupBy(changes, (c) => (isLook(c) ? `${c.part.name} ${c.gone} ${key(c)}` : c)).values()].flatMap((cs): Change[] => {
      const looks = cs.filter(isLook);
      return looks.length === 0 ? [...cs] : [join(looks)];
    });
  const first = (cs: readonly LookChange[]): LookChange => cs[0] as LookChange;
  const ofOne = merged((c) => `${shownBy(c)} ${c.col ?? ""}`, (cs) => ({ ...first(cs), look: listed(cs.map((c) => c.look)) }));
  const ofCells = merged(
    (c) => (c.col === null ? shownBy(c) : c.look),
    (cs) => ({ ...first(cs), at: cs.length > CELLS ? `${cs.slice(0, CELLS).map((c) => c.at).join(", ")} and ${cs.length - CELLS} more cells` : listed(cs.map((c) => c.at)) }),
  );
  return ofCells(ofOne(all));
}
const lookLost = (c: LookChange): string => `${shownBy(c)} ${areIs(c)} ${c.gone ? `${c.look} again` : `not ${c.look} any more`}`;
const areIs = (c: LookChange): string => (/ and /u.test(c.at) && c.col !== null ? "are" : "is");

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
    case "look":
      return `${partOf(c.part, "text" in c.of ? c.of : null)}: ${shownBy(c)} ${areIs(c)} ${c.gone ? `not ${c.look} any more` : `${c.look} now`}`;
    case "placed":
      return `${c.part.name}: ${c.now.said} ${c.how === "elsewhere" ? "was moved" : c.how === "turned" ? `is turned by ${c.now.turned ?? 0} degrees now` : `is ${c.how} now`}`;
    case "thing":
      return `${thingSaid(c.thing)} is ${c.gone ? "gone" : "new"}`;
  }
}

/** What `b` says and holds otherwise than `a`, a line each; none where a reader sees no difference. */
export function changedByHand<R>(kind: Lines<R>, a: R, b: R): string[] {
  const { all, shifted } = changesOf(kind, a, b);
  return [...new Set([...together(all).map(said), ...setSaid(setOtherwise(kind, a, b, shifted))])];
}

const rowOf = (cells: ReadonlyMap<number, Cell | null>): string => [...cells].toSorted(([i], [j]) => i - j).flatMap(([, c]) => c?.shown ?? []).join(" ");
/** All that a document says, a line or a row each, but in a slide's notes, which no print shows. */
export const wholeText = <R>(kind: Lines<R>, read: R): string => kind.parts(read).flatMap((p) => p.lines.flatMap((l) => (l.noted ? [] : [l.cells === null ? l.said : rowOf(l.cells)]))).join("\n");

/** A line, or a row, that `b` has otherwise than `a`, but in a slide's notes: as it read, null for a new one, as it reads, null for one that is gone, and how changedByHand says it. */
export interface Reworded {
  readonly was: string | null;
  readonly now: string | null;
  readonly said: string;
}
export function rewordedIn<R>(kind: Lines<R>, a: R, b: R): Reworded[] {
  return changesOf(kind, a, b).all.flatMap((c): Reworded[] => {
    if (c.k === "line") return (c.now ?? c.was)?.noted === true ? [] : [{ was: c.was?.said ?? null, now: c.now?.said ?? null, said: said(c) }];
    if (c.k !== "cell") return [];
    // The whole row, as a figure alone stands in many places.
    const row = (held: Cell | null): string => rowOf(new Map([...(c.row.cells ?? []), [c.col, held] as const]));
    return [{ was: row(c.was), now: row(c.now), said: said(c) }];
  });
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

const HALF = 0.5;
const BACK = "which they took out, stands there again";
const NONE_OF_IT = "all of it is not there";
const shareIn = (lines: readonly Line[], holds: (text: string) => boolean): number => (lines.length === 0 ? 1 : lines.filter((l) => holds(l.text)).length / lines.length);

type CellChange = Extract<Change, { k: "cell" }>;
/** A column put in by hand in the last version, with its cells where that has them: under its own heading it may stand with others. */
function columnIn<R>(c: Extract<Change, { k: "column" }>, last: Last<R>): { readonly how: "stands" | "changed" | "gone"; readonly cells: readonly CellChange[] } {
  const pairs = last.pairs(c.part);
  if (c.gone || pairs === null) return { how: "stands", cells: [] };
  const to = pairs.column(c.col) ?? -1;
  const cells = [...pairs.to].flatMap(([row, n]) => {
    const [now, is] = [row.cells?.get(c.col), n.cells?.get(to)];
    return now === undefined ? [] : [{ cell: { k: "cell" as const, part: c.part, row, col: c.col, was: null, now }, stands: is !== undefined && (is.key === now.key || is.shown === now.shown) }];
  });
  const stand = cells.filter((x) => x.stands);
  if (cells.length > 0 && stand.length >= cells.length * HALF) return { how: "stands", cells: [] };
  const isHeaded = c.head !== "" && stand.some((x) => x.cell.now.shown === c.head);
  return { how: isHeaded ? "changed" : "gone", cells: cells.map((x) => x.cell) };
}

/** What the last version has in place of a change by hand; none where that stands. `often`: how often `b` has a line. */
function lost<R>(c: Change, last: Last<R>, often: (text: string) => number): string[] {
  switch (c.k) {
    case "part": {
      if (c.now === null) {
        const stands = c.was !== null && c.was.lines.length > 0 && shareIn(c.was.lines, (t) => last.often(t) > often(t)) > HALF;
        return stands ? [`${c.was?.name ?? ""}, ${BACK}`] : [];
      }
      const part = c.now;
      if (last.part(part) === undefined || shareIn(part.lines, (t) => last.holds(t)) < HALF) return [NONE_OF_IT];
      return part.lines.flatMap((now) => lost({ k: "line", part, was: null, now, after: null }, last, often));
    }
    case "line": {
      if (c.now === null) return c.was !== null && last.often(c.was.text) > often(c.was.text) ? [`${quoted(c.was.said)}, ${BACK}`] : [];
      if (last.holds(c.now.text)) return [];
      const [is, isSame] = [last.pairs(c.part)?.to.get(c.now), last.pairs(c.part)?.isSame];
      if (is !== undefined && isSame?.(c.now) === true) return [];
      const [fate, isBack] = [is === undefined ? "lost" : fateOf(is.text, c.was?.text ?? "", c.now.text), c.was !== null && last.holds(c.was.text)];
      if (fate === "stands" || (fate !== "lost" && !isBack)) return [];
      if (c.was === null || !isBack) return [`${quoted(c.now.said)} is not there`];
      const [was, now] = apart(c.was.text, c.now.text);
      return now === "" ? [`${quoted(was)}, ${BACK}`] : [`${quoted(now)} is ${was === "" ? "not there" : `${quoted(was)} again`}`];
    }
    case "column": {
      const { how, cells } = columnIn(c, last);
      if (how === "stands") return [];
      if (how === "changed") return cells.flatMap((x) => lost(x, last, often));
      return [`their column ${columnName(c.col)}${c.head === "" ? "" : ` (${quoted(c.head)})`} is not there`];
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
      if (c.now === null) return is?.key === c.was?.key ? [`${name}: ${is === null ? "" : shows(is)}, ${BACK}`] : [];
      if (is === null) return [`${name}: ${shows(c.now)} is not there`];
      return is.key === c.was?.key ? [`${name}: ${shows(c.now)} is ${shows(is)} again`] : [];
    }
    case "order": {
      const [was, now] = [c.was, c.now].map((all) => astray(all.map((t) => last.place(t)).filter((p) => p >= 0)));
      return (was ?? 0) < (now ?? 0) ? [`the ${c.what}s stand in the old order again, and not in theirs`] : [];
    }
    case "look":
    case "placed": {
      const [now, pairs] = [last.part(c.part), last.pairs(c.part)];
      if (now === undefined || pairs === null) return [];
      if (c.k === "placed") {
        const is = now.placed.find((p) => p.id === c.now.id);
        return is !== undefined && movedBy(c.was, is) === null && movedBy(c.now, is) !== null ? [`${c.now.said} ${c.how === "elsewhere" ? "is back where it was" : "has its old size again"}`] : [];
      }
      const has = "text" in c.of ? (c.col === null ? pairs.to.get(c.of)?.looks : pairs.to.get(c.of)?.cells?.get(pairs.column(c.col) ?? -1)?.looks) : now.placed.find((p) => "id" in c.of && p.id === c.of.id)?.looks;
      const had = "text" in c.of && c.col !== null ? c.of.cells?.get(c.col)?.looks : c.of.looks;
      if (has === undefined || had === undefined || !sameWords(had, has)) return [];
      const still = c.which.filter((i) => shown(has[i]?.marks ?? [], c.look)).length > c.which.length * HALF;
      return still !== c.gone ? [] : [lookLost(c)];
    }
    // Things are looked for by themselves (put-in-lost.ts).
    case "thing":
      return [];
  }
}
const isWords = (c: Cell): boolean => c.formula === null && /\p{L}/u.test(c.shown);

/** As much of a sentence as is wanted to put it back. */
const SENTENCE = 160;
/** What the last version has in place of what a person typed, that is not what was there before: other words, or another figure. */
function changedOn<R>(c: Change, last: Last<R>): { readonly how: "anew" | "figure"; readonly seen: string }[] {
  if (c.k === "part" && c.now !== null) {
    const part = c.now;
    return part.lines.flatMap((now) => changedOn({ k: "line", part, was: null, now, after: null }, last));
  }
  if (c.k === "column") {
    const { how, cells } = columnIn(c, last);
    return how === "changed" ? cells.flatMap((x) => changedOn(x, last)) : [];
  }
  if ((c.k !== "line" && c.k !== "cell") || c.now === null) return [];
  const pairs = last.pairs(c.part);
  if (c.k === "line") {
    const is = pairs?.to.get(c.now);
    if (is === undefined || last.holds(c.now.text) || pairs?.isSame?.(c.now) === true || (c.was !== null && last.holds(c.was.text))) return [];
    const how = fateOf(is.text, c.was?.text ?? "", c.now.text);
    return how === "anew" || how === "figure" ? [{ how, seen: `"${cut(c.now.said, SENTENCE)}" is now "${cut(is.said, SENTENCE)}"` }] : [];
  }
  const is = pairs?.to.get(c.row)?.cells?.get(pairs.column(c.col) ?? -1);
  if (is === undefined || is.key === "" || is.key === c.now.key || is.key === c.was?.key || is.shown === c.now.shown || sameShape(is, c.now)) return [];
  const how = isWords(is) && isWords(c.now) ? fateOf(is.shown, c.was?.shown ?? "", c.now.shown) : "figure";
  const name = cellName(c.row, c.col, c.now.at);
  return how === "stands" ? [] : [how === "anew" ? { how, seen: `${name}: ${shows(c.now)} is now ${shows(is)}` } : { how: "figure", seen: `${name}: ${shows(c.now)} is ${shows(is)} now` }];
}
/** The words a change took and brought, or both lines whole where they are short. */
function apart(was: string, now: string): readonly [string, string] {
  if (was.length <= WHOLE && now.length <= WHOLE) return [was, now];
  const each = excerpts(was, now);
  return [each.map((e) => e.was), each.map((e) => e.now)].map((ts) => ts.filter((t) => t !== "").join(" … ")) as [string, string];
}

/** The places a change is of, as a check that finds the same names them too. */
function placesOf(c: Change): string[] {
  if (c.k === "line") return c.now === null ? [] : [c.now.text];
  if (c.k !== "cell" && c.k !== "column") return [];
  const cells = c.k === "column" ? c.cells : c.now === null ? [] : [c.now];
  return [...(c.k === "cell" ? [c.row.text] : []), ...cells.map((x) => placeOf(c.part.name, x.at))];
}

/** What the key of a finding of this file starts with. */
const BY_HAND = "by hand ";
export const isByHand = ({ key }: Pick<Finding, "key">): boolean => key.startsWith(BY_HAND);
/** Losses one line names of a part; the rest are counted. */
const NAMED = 5;

const someOf = (texts: readonly string[]): string => `${texts.slice(0, NAMED).join("; ")}${texts.length > NAMED ? `; and ${texts.length - NAMED} more` : ""}`;

const AFTER = "after your last turn";
const NO_MORE = `the person changed this ${AFTER}, and the file has it no more: `;
/** Losses of one part in one finding, under a key of `sort`. */
function saidOf(sort: string, at: string, texts: readonly string[], places: readonly string[]): Finding {
  return {
    ...{ key: `${BY_HAND}${sort}`, at, rank: 1, places },
    seen: `${NO_MORE}${someOf(texts)}`,
    fix: PUT_BACK,
  };
}
const PUT_BACK = "Put it back, unless this request asked to change it";
/** A loss of something that has no line. */
export const UNNAMED_LOST: Finding = {
  ...{ key: `${BY_HAND}unnamed`, at: "the file", rank: 1, places: [] },
  seen: `the person changed it ${AFTER} in something ao cannot name, and that stands again as it was before`,
  fix: PUT_BACK,
};

/** Such a finding of a change that was made at another time than after the last turn. */
export const madeAt = (when: string, f: Finding): Finding => ({ ...f, seen: f.seen.replace(AFTER, when) });

/** What a finding's key starts with where the person's words were only put in other ones, as they may have asked. */
const ANEW = `${BY_HAND}anew `;
export const isAnew = ({ key }: Pick<Finding, "key">): boolean => key.startsWith(ANEW);
/** And where something else stands that is not what was there before: the request may have asked for it. */
const FIGURE = "figure ";
export const isOther = ({ key }: Pick<Finding, "key">): boolean => key.startsWith(`${BY_HAND}${FIGURE}`);
/** Such a finding as it is said of a turn that is over. */
export const asOver = (f: Finding): Finding => (isOther(f) ? { ...f, seen: f.seen.replace(NO_MORE, ""), fix: "Put theirs back, unless they asked to change it" } : f);

/** What a person changed by hand from `a` to `b` that `c` has not, a finding a part, and one a kind for its things that are no line; and what it says in other words. */
export function lostByHand<R>(kind: Lines<R>, a: R, b: R, c: R): Finding[] {
  const last = new Last(kind, b, c);
  const counts = new Map<string, number>();
  for (const l of kind.parts(b).flatMap((p) => p.lines)) counts.set(l.text, (counts.get(l.text) ?? 0) + 1);
  const often = (t: string): number => counts.get(t) ?? 0;
  const made = changesOf(kind, a, b);
  const left = together(made.all.filter((c) => !isLook(c) || lost(c, last, often).length > 0));
  const lines = left.flatMap((change) => {
    const at = change.k === "part" ? (change.now ?? change.was)?.name ?? "" : change.k === "thing" ? change.thing.home : change.k === "order" ? change.at : change.part.name;
    return (isLook(change) ? [lookLost(change)] : lost(change, last, often)).map((seen) => ({ at, seen, places: placesOf(change) }));
  });
  const set = setOtherwise(kind, a, b, made.shifted);
  const all = [...lines, ...(set.length === 0 ? [] : setBack(set, setOtherwise(kind, b, c, false)))];
  // What came back with its slide or its sheet is said with that.
  const again = takenOutAndBack(kind, a, b, c).filter((t) => TOLD.has(t.kind) && !lines.some((l) => l.seen === `${t.home}, ${BACK}`));
  const whole = new Set(all.flatMap((x) => (x.seen === NONE_OF_IT ? [x.at] : [])));
  const things = putInAndLost(kind, a, b, c);
  // A note whose words stand in the text now is not lost, nor is one said to be that stood on a part named whole.
  const alone = things.filter((t) => isPutIn(t) && !whole.has(t.home) && !(isNote(t) && t.words !== "" && last.holds(t.words.replace(/\s+/gu, " ").trim())));
  const also = placesOfLines(things, all, whole);
  const changed = made.all.flatMap((c) => changedOn(c, last).map((x) => ({ ...x, at: c.k === "part" ? (c.now?.name ?? "") : "part" in c ? c.part.name : "", places: placesOf(c) })));
  const each = (how: "anew" | "figure"): [string, string[], string[]][] =>
    [...Map.groupBy(changed.filter((x) => x.how === how), (x) => x.at)].map(([at, xs]) => [at, [...new Set(xs.map((x) => x.seen))], xs.flatMap((x) => x.places)]);
  return [
    ...each("anew").map(([at, texts, places]): Finding => ({ ...{ key: `${ANEW}${at} ${texts.join("|")}`, at, rank: 1, places }, seen: someOf(texts), fix: "Put their words back, unless they asked for other ones" })),
    ...each("figure").map(([at, texts, places]) => saidOf(`${FIGURE}${at} ${texts.join("|")}`, at, texts, places)),
    ...[...Map.groupBy(all, (x) => x.at)].map(([at, each], k) => {
      const texts = [...new Set(each.map((x) => x.seen))];
      return saidOf(`${at} ${texts.join("|")}`, at, texts, [...each.flatMap((x) => x.places), ...(k === 0 ? also : [])]);
    }),
    // By kind, as a reply may say of one that it went.
    ...[...Map.groupBy(again, (t) => `${t.kind} ${t.home}`).values()].map((ts) => saidOf(`back ${keyOf(ts)}`, ts[0]?.home ?? "", ts.map((t) => `${thingsSaid(t.kind, [t])}, ${BACK}`), ts.flatMap(placesOfThing))),
    ...[...Map.groupBy(alone, (t) => `${t.kind} ${t.home}`).values()].map((ts) => saidOf(keyOf(ts), ts[0]?.home ?? "", ts.map((t) => `${thingsSaid(t.kind, [t])} is not there`), ts.flatMap(placesOfThing))),
  ];
}

/** What was changed from `a` to `b` and is not in `c`, another document made from `a`: a line each, as changedByHand says it. */
export function changedElsewhere<R>(kind: Lines<R>, a: R, b: R, c: R): string[] {
  const last = new Last(kind, b, c);
  const often = Map.groupBy(kind.parts(b).flatMap((p) => p.lines), (l) => l.text);
  const missing = changesOf(kind, a, b).all.filter((x) => lost(x, last, (t) => often.get(t)?.length ?? 0).length > 0);
  const things = putInAndLost(kind, a, b, c).filter(isPutIn);
  return [...new Set([...together(missing).map(said), ...things.map((t) => `${thingSaid(t)} is new`)])];
}
