// A workbook that two or more people's copies of one workbook were joined into, cell by cell: what one of them alone
// changed and the joined one still has as it was. lost-in-merge.ts does the same for texts, line by line.
import type { BookRead } from "./book-things.ts";
import { cellName, labelOf, sameShape, shiftedIn, shows, withMoved } from "./by-hand.ts";
import { bookLines, columnName, type Cell, type Line, type Part } from "./lines.ts";
import { joinedFrom, startedFrom, timesOf } from "./lost-in-merge.ts";
import { cut } from "./things.ts";

/** A copy by its name. */
export interface BookDraft {
  readonly name: string;
  readonly book: BookRead;
}
/** What the copy `by` does that the joined workbook lacks, and what stands at that place in it. */
export interface LostInBook {
  readonly by: string;
  readonly at: string;
  readonly does: string;
  readonly here: string;
  /** What a reply that tells of it has in it, each word between strokes. */
  readonly words: string;
}

/** What a copy has otherwise than the workbook all started from; `part`, `line` and `col` are that one's, or the copy's for what is new. */
type Change =
  | { readonly k: "cell"; readonly part: Part; readonly line: Line; readonly col: number; readonly was: Cell | null; readonly now: Cell | null }
  | { readonly k: "row"; readonly part: Part; readonly line: Line; readonly isNew: boolean; readonly id: string }
  | { readonly k: "column"; readonly part: Part; readonly col: number; readonly head: string; readonly isNew: boolean }
  | { readonly k: "sheet"; readonly part: Part; readonly isNew: boolean };

/** Where a sheet of the first workbook, its rows and its columns stand in a copy. */
interface Seat {
  readonly part: Part;
  readonly to: ReadonlyMap<Line, Line>;
  readonly column: (n: number) => number | undefined;
}
interface Copy {
  readonly name: string;
  readonly seats: ReadonlyMap<Part, Seat>;
  /** Each under its place in the first workbook, or under its words. */
  readonly changes: ReadonlyMap<string, Change>;
  readonly shown: ReadonlySet<string>;
  /** What is typed in its rows. */
  readonly rows: ReadonlySet<string>;
  /** Whether rows or columns stand elsewhere, which the formulas follow. */
  readonly shifted: boolean;
}

/** The share of a row that it still holds where it is the same. */
const MOST = 0.5;
/** Cells of a row up to which one that was changed may be most of it. */
const FEW = 2;

const cellsIn = (parts: readonly Part[]): (readonly [Part, Cell])[] => parts.flatMap((p) => p.lines.flatMap((l) => [...(l.cells?.values() ?? [])].map((c) => [p, c] as const)));
const shownIn = (parts: readonly Part[]): ReadonlySet<string> => new Set(cellsIn(parts).map(([, c]) => c.shown));
const rowsIn = (parts: readonly Part[]): ReadonlySet<string> => new Set(parts.flatMap((p) => p.lines.map((l) => l.text)));

/** A copy with its sheets, which take their time to read. */
interface Laid extends BookDraft {
  readonly sheets: readonly Part[];
  readonly times: ReadonlyMap<string, number>;
}
function laid(d: BookDraft): Laid {
  const sheets = bookLines.parts(d.book).filter((p) => p.chart !== true);
  return { ...d, sheets, times: timesOf(cellsIn(sheets).map(([p, c]) => `${p.name} ${c.key}`)) };
}

/** The first words of a row, which tell it from the others. */
const nameOf = (l: Line): string => labelOf(l, -1);
const isWorded = (text: string): boolean => /\p{L}/u.test(text);
const headOf = (part: Part, col: number): string => part.lines.map((l) => l.cells?.get(col)).find((c) => c !== undefined)?.shown ?? "";
const colsOf = (part: Part): number[] => [...new Set(part.lines.flatMap((l) => [...(l.cells?.keys() ?? [])]))];
/** The rows whose first words no other row of the sheet begins with, by these. */
const named = (part: Part): ReadonlyMap<string, Line> =>
  new Map([...Map.groupBy(part.lines, nameOf)].flatMap(([name, [l, ...more]]) => (name === "" || l === undefined || more.length > 0 ? [] : [[name, l] as const])));

/** The share of its cells that a row still holds. */
function kept(o: Line, n: Line, column: Seat["column"]): number {
  const cells = [...(o.cells ?? [])];
  return cells.length === 0 ? 1 : cells.filter(([c, was]) => n.cells?.get(column(c) ?? -1)?.key === was.key).length / cells.length;
}

/** A row with a name of its own is known by that; one between two of these that moved alike moved with them; and the others
 *  are known by all they hold and by their place, where they still hold most of it. */
function seatOf(was: Part, part: Part): Seat {
  const { to, column } = withMoved(part, was, bookLines.pairs(was, part));
  const [olds, news, at] = [named(was), named(part), new Map(part.lines.map((l) => [l.row, l] as const))];
  const byName = new Map([...olds].flatMap(([name, l]) => { const n = news.get(name); return n === undefined ? [] : [[l, n] as const]; }));
  const taken = new Set(byName.values());
  const by = was.lines.map((l) => { const n = byName.get(l); return n === undefined ? null : (n.row ?? 0) - (l.row ?? 0); });
  const below = by.map((d) => d);
  for (let k = below.length - 2; k >= 0; k--) below[k] ??= below[k + 1] ?? null;
  let above: number | null = null;
  const others = was.lines.flatMap((l, k): [Line, Line][] => {
    above = by[k] ?? above;
    if (byName.has(l)) return [];
    const n = above !== null && below[k] === above ? at.get((l.row ?? 0) + above) : to.get(l);
    if (n === undefined || taken.has(n) || ((l.cells?.size ?? 0) > FEW && kept(l, n, column) < MOST)) return [];
    taken.add(n);
    return [[l, n]];
  });
  return { part, to: new Map([...others, ...byName]), column };
}

function isOther(was: Cell | null, now: Cell | null, shifted: boolean): boolean {
  if (was === null || now === null) return was !== now;
  if (was.key === now.key) return false;
  return was.formula === null && now.formula === null ? was.shown !== now.shown : !(shifted && sameShape(was, now));
}

/** The rows of one workbook's sheet that the other's lacks: by their first words, where it has these nowhere, else by all
 *  they hold, where the rows right above and below are surely the same in both and so none was taken for another. */
function rowsOnly(on: Part, stands: (l: Line) => boolean, isSame: (l: Line) => boolean, other: Pick<Copy, "shown" | "rows">): { readonly line: Line; readonly id: string }[] {
  const times = Map.groupBy(on.lines, (l) => l.text);
  return on.lines.flatMap((line, k) => {
    if (stands(line) || nameOf(line) === "") return [];
    if (!other.shown.has(nameOf(line))) return [{ line, id: nameOf(line) }];
    const beside = [on.lines[k - 1], on.lines[k + 1]].filter((l) => l !== undefined);
    return !other.rows.has(line.text) && times.get(line.text)?.length === 1 && beside.every(isSame) ? [{ line, id: line.text }] : [];
  });
}

/** What a copy has otherwise in one sheet. What has no words of its own, or has them in the other workbook too, is not known to be new or gone. */
function changesIn(was: Part, { part, to, column }: Seat, shifted: boolean, first: Pick<Copy, "shown" | "rows">, copy: Pick<Copy, "shown" | "rows">): Change[] {
  const cols = colsOf(was);
  const back = new Map(cols.flatMap((c) => { const t = column(c); return t === undefined ? [] : [[t, c] as const]; }));
  const from = new Map([...to].map(([o, n]) => [n, o] as const));
  const isSame = (o: Line | undefined, n: Line | undefined): boolean => o !== undefined && n !== undefined && kept(o, n, column) >= MOST;
  const cells = [...to].flatMap(([line, n]) =>
    [...back].map(([t, col]) => ({ k: "cell" as const, part: was, line, col, was: line.cells?.get(col) ?? null, now: n.cells?.get(t) ?? null })));
  const whole = (isNew: boolean, on: Part, known: ReadonlySet<string>) => (col: number): Change[] => {
    const head = headOf(on, col);
    return !isWorded(head) || known.has(head) ? [] : [{ k: "column", part: on, col, head, isNew }];
  };
  return [
    ...cells.filter((c) => isOther(c.was, c.now, shifted)),
    ...rowsOnly(part, (n) => from.has(n), (n) => isSame(from.get(n), n), first).map((x): Change => ({ k: "row", part, ...x, isNew: true })),
    ...rowsOnly(was, (o) => to.has(o), (o) => isSame(o, to.get(o)), copy).map((x): Change => ({ k: "row", part: was, ...x, isNew: false })),
    ...colsOf(part).filter((t) => !back.has(t)).flatMap(whole(true, part, first.shown)),
    ...cols.filter((c) => column(c) === undefined).flatMap(whole(false, was, copy.shown)),
  ];
}

const keyOf = (c: Change): string => {
  if (c.k === "cell") return `cell ${c.part.name} ${c.line.row} ${c.col}`;
  const words = c.k === "row" ? c.id : c.k === "column" ? c.head : "";
  return `${c.k} ${c.isNew ? "new" : "gone"} ${c.part.name} ${words}`;
};

function copyOf({ book: first, sheets: olds }: Laid, { name, book, sheets: news }: Laid): Copy {
  const same = bookLines.same(first, book);
  const seats = new Map(olds.flatMap((part) => { const is = news.find((n) => n.of === same.get(part.of)); return is === undefined ? [] : [[part, seatOf(part, is)] as const]; }));
  const shifted = [...seats.values()].some(shiftedIn);
  const [was, now] = [olds, news].map((ps) => ({ shown: shownIn(ps), rows: rowsIn(ps) })) as [Pick<Copy, "shown" | "rows">, Pick<Copy, "shown" | "rows">];
  const stand = new Set([...seats.values()].map((s) => s.part));
  const changes = [
    ...news.filter((p) => !stand.has(p) && p.lines.length > 0).map((part): Change => ({ k: "sheet", part, isNew: true })),
    ...olds.filter((p) => !seats.has(p) && p.lines.length > 0).map((part): Change => ({ k: "sheet", part, isNew: false })),
    ...[...seats].flatMap(([part, seat]) => changesIn(part, seat, shifted, was, now)),
  ];
  return { name, seats, changes: new Map(changes.map((c) => [keyOf(c), c])), ...now, shifted };
}

/** Whether a copy leaves alone what `c` changes: it has the place, as it was. What goes takes with it all that others changed in it. */
function leaves(copy: Copy, c: Change): boolean {
  if (copy.changes.has(keyOf(c))) return false;
  if (c.k !== "cell" && c.isNew) return true;
  const seat = copy.seats.get(c.part);
  if (seat === undefined) return false;
  const changes = [...copy.changes.values()].filter((x) => x.part === c.part);
  if (c.k === "sheet") return changes.length === 0;
  if (c.k === "column") return seat.column(c.col) !== undefined && !changes.some((x) => x.k === "cell" && x.col === c.col);
  const is = seat.to.get(c.line);
  if (is === undefined) return false;
  return c.k === "row" ? is.text === c.line.text && !changes.some((x) => x.k === "cell" && x.line === c.line) : seat.column(c.col) !== undefined;
}
/** Whether the joined workbook has the change. */
function has(joined: Copy, c: Change): boolean {
  const is = joined.changes.get(keyOf(c));
  return is !== undefined && (is.k !== "cell" || c.k !== "cell" || !isOther(c.now, is.now, joined.shifted));
}

/** Where the joined workbook lacks the change, what stands there; null where it may have it in another way. */
function lack(joined: Copy, c: Change, isFromCopy: (words: string) => boolean): Omit<LostInBook, "by"> | null {
  if (!leaves(joined, c)) return null;
  switch (c.k) {
    case "sheet": {
      const words = c.part.name.replace(/^sheet "(.*)"$/u, "$1");
      if (!c.isNew) return { at: c.part.name, does: "alone takes this sheet out", here: "it stands here", words };
      return { at: "the file", does: `alone puts in the ${c.part.name}`, here: "it is not here", words };
    }
    case "column":
      if (!c.isNew) return { at: c.part.name, does: `alone takes out the column "${cut(c.head)}"`, here: "it stands here", words: c.head };
      return joined.shown.has(c.head) ? null : { at: c.part.name, does: `alone puts in a column "${cut(c.head)}"`, here: "it is not here", words: c.head };
    case "row": {
      if (!c.isNew) return { at: c.part.name, does: `alone takes out the row "${cut(c.line.said)}"`, here: "it stands here", words: nameOf(c.line) };
      // A row that no copy has may say in other words what this one did.
      const isBare = [...joined.changes.values()].every((x) => x.k !== "row" || !x.isNew || x.part.name !== c.part.name || isFromCopy(nameOf(x.line)));
      return (c.id === c.line.text ? joined.rows.has(c.id) : joined.shown.has(c.id)) || !isBare ? null : { at: c.part.name, does: `alone puts in the row "${cut(c.line.said)}"`, here: "it is not here", words: nameOf(c.line) };
    }
    case "cell": {
      const seat = joined.seats.get(c.part);
      const [line, col] = [seat?.to.get(c.line), seat?.column(c.col)];
      if (seat === undefined || line === undefined || col === undefined) return null;
      // Words that stand elsewhere may have been put there; but a word that the column had already, as "done", says it of each row.
      const isUsual = c.part.lines.some((l) => l.cells?.get(c.col)?.shown === c.now?.shown);
      if ((joined.shifted && sameShape(c.was, c.now)) || (c.now !== null && isWorded(c.now.shown) && c.now.formula === null && !isUsual && joined.shown.has(c.now.shown))) return null;
      const at = `${seat.part.name}, ${cellName(line, col, `${columnName(col)}${line.row ?? ""}`)}`;
      const words = [nameOf(c.line), (c.now ?? c.was)?.shown ?? ""].filter((w) => w !== "").join("|");
      if (c.now === null) return { at, does: `alone takes out ${c.was === null ? "" : shows(c.was)}`, here: "it stands here", words };
      return c.was === null ? { at, does: `alone puts in ${shows(c.now)}`, here: "the cell is empty here", words } : { at, does: `changes ${shows(c.was)} to ${shows(c.now)}, which nobody else touched`, here: "the old one stands here", words };
    }
  }
}

/** What the workbook `joined` lacks of the changes of the copies it was joined from; none where it is no such workbook, or
 *  the one that they all started from is not among them. */
export function lostInBooks(joined: BookDraft, drafts: readonly BookDraft[]): LostInBook[] {
  const is = laid(joined);
  const started = startedFrom(is.times, drafts.map(laid));
  if (started === null) return [];
  const { first, others } = started;
  const [now, copies] = [copyOf(first, is), others.map((d) => copyOf(first, d))];
  const own = (copy: Copy): Change[] => [...copy.changes.values()].filter((c) => copies.every((o) => o === copy || leaves(o, c)));
  // What is reckoned follows the rows that others put in.
  const changes = [...now.changes.values()].filter((c) => c.k !== "cell" || (c.now ?? c.was)?.formula === null).map((c) => copies.filter((copy) => has(copy, c)));
  const each = copies.map((copy) => {
    const all = own(copy);
    return { draft: { copy, all }, there: all.filter((c) => has(now, c)).length, all: all.length, only: changes.filter((by) => by.length === 1 && by[0] === copy).length };
  });
  const from = joinedFrom(each, { own: changes.length, theirs: changes.filter((by) => by.length > 0).length });
  return from.flatMap(({ copy, all }) => all.flatMap((c) => {
    const lacks = lack(now, c, (words) => copies.some((o) => o.shown.has(words)));
    return lacks === null ? [] : [{ by: copy.name, ...lacks }];
  }));
}
