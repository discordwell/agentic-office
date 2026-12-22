// A formula typed on a line of the lines an insert adds is in the numbers its own lines use: a number or letter of
// those lines names the new line itself, and every other reference names a line as the folder shows it. Once saved,
// each reference points at the cells it named. Where a reference could also mean the line laid out at that number, or
// the new line another insert of the save adds there, the receipt says which it took and what to write for the other.
import {
  refText,
  tokenizeFormula,
  type CellText,
  type Corner,
  type Target,
} from "../../core/formula/index.ts";
import { lineLabel } from "../../core/refs/index.ts";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters } from "@agentic-office/types";
import { anchored, mapped } from "./changed.ts";
import type { PlusRun, SheetEdit, Under } from "./edits.ts";
import {
  areaOf,
  asLeft,
  holds,
  movesOf,
  type Kept,
  type Line,
  type Moves,
  type Ref,
} from "./inserted.ts";

type Axis = Under["axis"];

/** The lines an insert line adds, as its own lines name them: `count` of them after line `after` as laid out. */
export interface Run extends PlusRun {
  readonly axis: Axis;
  readonly after: number;
}

const inRun = (n: number, r: Run): boolean => n > r.after && n <= r.after + r.count;

/** Which of the lines a run adds is its line `n`, from 1; null for a `+ |` line that adds none. */
function nthOf(n: number, r: Run): number | null {
  if (r.rows === undefined) return n - r.after;
  const k = r.rows.indexOf(n - r.after - 1);
  return k < 0 ? null : k + 1;
}

/** The sheet's insert lines; a `+ |` line's rows go by no number. */
const runsOf = (edits: readonly Line[]): Run[] =>
  edits.flatMap((e) =>
    e.kind === "insert" && e.values === null
      ? [{ axis: e.axis, after: e.after, count: e.count, text: e.from.after.trim() }]
      : [],
  );

/** Where the save leaves line `n` as a reference names it: a line of one of `runs` is that new line. */
const placeIn =
  (edits: readonly Line[], runs: readonly Run[]) =>
  (n: number, axis: Axis): number | null => {
    const r = runs.find((x) => x.axis === axis && inRun(n, x));
    if (r === undefined) return mapped(n, axis, edits);
    const k = nthOf(n, r);
    return k === null ? null : anchored(r.after, axis, edits) + k;
  };

export type Place = ReturnType<typeof placeIn>;

/** The numbers along `axis` a reference names: none for whole columns read along rows, or whole rows along columns. */
export function numbersOf(t: Ref, axis: Axis): number[] {
  const g = t.target;
  const rows = axis === "rows";
  if (g.kind === "cell") return [rows ? g.a.row.n : g.a.col.n];
  if (g.kind === "area") return rows ? [g.a.row.n, g.b.row.n] : [g.a.col.n, g.b.col.n];
  if (g.kind === "rows" || g.kind === "cols")
    return (g.kind === "rows") === rows ? [g.a.n, g.b.n] : [];
  return [];
}

/** A reference's target with each row and column where `to` puts it; null when it puts one nowhere. */
function moveTarget(g: Target, to: Place): Target | null {
  const corner = (c: Corner, axis: Axis): Corner | null => {
    const n = to(c.n, axis);
    return n === null ? null : { ...c, n };
  };
  const cell = (c: CellText): CellText | null => {
    const [row, col] = [corner(c.row, "rows"), corner(c.col, "cols")];
    return row === null || col === null ? null : { row, col };
  };
  switch (g.kind) {
    case "cell": {
      const a = cell(g.a);
      return a === null ? null : { kind: "cell", a };
    }
    case "area": {
      const [a, b] = [cell(g.a), cell(g.b)];
      return a === null || b === null ? null : { kind: "area", a, b };
    }
    case "rows":
    case "cols": {
      const axis = g.kind === "rows" ? "rows" : "cols";
      const [a, b] = [corner(g.a, axis), corner(g.b, axis)];
      return a === null || b === null ? null : { kind: g.kind, a, b };
    }
    default:
      return g;
  }
}

/** Whether a reference of a formula on `sheet` names that sheet's cells, with its name or without. */
export const ownSheet = (t: Ref, sheet: string): boolean =>
  t.prefix === null ||
  (t.prefix.book === null && t.prefix.last === null && t.prefix.first?.toLowerCase() === sheet.toLowerCase());

/** A reference with each row and column where `to` puts it; null when it puts one nowhere. */
function renumbered(t: Ref, to: Place): string | null {
  const target = moveTarget(t.target, to);
  return target === null ? null : refText(t.prefix, target);
}

/** A new line's cell whose line types a formula. */
export type NewCell = Extract<SheetEdit, { kind: "set" }> & {
  readonly under: Under;
  readonly value: string;
};

export type NewFormula =
  | {
      readonly kind: "written";
      /** The formula as the save writes it once its inserts are made. */
      readonly formula: string;
      /** The receipt's line for each reference that could have meant other cells, and which it took. */
      readonly said: readonly string[];
    }
  /**
   * A reference names a line the same save deletes, or a new row no save writes: the cell is not written, and
   * `expected` says what to write.
   */
  | { readonly kind: "deleted"; readonly problem: string; readonly expected: string };

interface Read {
  readonly model: WorkbookModel;
  readonly moves: ReadonlyMap<string, Moves>;
  readonly m: Moves;
  readonly src: string;
  readonly keep: readonly Kept[];
}

/** The formula as saved with one reference, `t`, written as `text`. */
function withRef(r: Read, t: Ref, text: string): string | null {
  // asLeft takes its references in the formula's order.
  const keep = [...r.keep.filter(([k]) => k !== t), [t, text] as const].toSorted(
    ([a], [b]) => a.start - b.start,
  );
  const out = asLeft(r.src, r.m.sheet.key, keep, r.model, r.moves);
  return out === null ? null : `=${out}`;
}

const lineWord = (axis: Axis, n: number): string =>
  axis === "rows" ? `row ${n}` : `column ${columnLetters(n)}`;

/**
 * The receipt's line for a reference that could have meant other cells: one of the new lines that names cells laid
 * out at its number, or one that names the new lines another insert adds at that number. null when it could not.
 */
function readingNote(
  r: Read,
  e: NewCell,
  at: string,
  saved: string,
  t: Ref,
  own: Run,
): string | null {
  const nums = numbersOf(t, own.axis);
  const area = areaOf(t);
  const mine = nums.some((n) => inRun(n, own));
  const run = mine
    ? own
    : runsOf(r.m.edits).find((x) => x.axis === own.axis && nums.some((n) => inRun(n, x)));
  if (area === null || run === undefined || (mine && !holds(r.m.sheet, area))) return null;
  const asLaid = renumbered(t, placeIn(r.m.edits, []));
  const alt = mine ? asLaid : renumbered(t, placeIn(r.m.edits, [run]));
  const altFormula = alt === null ? null : withRef(r, t, alt);
  if (asLaid === null || altFormula === null) return null;
  const first = Math.min(...nums.filter((n) => inRun(n, run)));
  const label = lineLabel(r.model, r.m.sheet, own.axis === "rows" ? "row" : "col", first);
  const now = mapped(first, own.axis, r.m.edits);
  const named = label === "" ? "" : ` ("${label}")`;
  const laid = `as laid out${named}${now === null ? "" : `, now ${lineWord(own.axis, now)}`}`;
  const what = `${run.count > 1 ? "a" : "the"} new ${own.axis === "rows" ? "row" : "column"}`;
  const ref = r.src.slice(t.start, t.end);
  const head = `${e.from.file} line ${e.from.lines[0] ?? 0}, ${e.at}: ${e.value}, reads ${lineWord(own.axis, first)} in ${ref}`;
  const saves = `(saved as ${saved} in ${at})`;
  const write = `for that, write \`${at}: ${altFormula}\` once saved`;
  return mine
    ? `${head} as ${what} ${saves}, not as ${lineWord(own.axis, first)} ${laid}; ${write}`
    : `${head} ${laid} ${saves}, not as ${what} of \`${run.text}\`; ${write}`;
}

/** Why a formula of a new line is not written: its reference `t` names a line the save deletes; null if none. */
function namesDeleted(r: Omit<Read, "keep">, e: NewCell, t: Ref): NewFormula | null {
  const at = (axis: Axis): number | undefined =>
    numbersOf(t, axis).find((n) => mapped(n, axis, r.m.edits) === null);
  const [row, col] = [at("rows"), at("cols")];
  const axis = row === undefined ? "cols" : "rows";
  const n = row ?? col;
  if (n === undefined) return null;
  const label = lineLabel(r.model, r.m.sheet, axis === "rows" ? "row" : "col", n);
  const line = `${lineWord(axis, n)}${label === "" ? "" : ` ("${label}")`}`;
  return {
    kind: "deleted",
    problem: `${r.src.slice(t.start, t.end)} in ${e.value} names ${line} as laid out, which this save deletes`,
    expected: `write it again once saved, by the cells it reads as the folder then shows them, or keep ${lineWord(axis, n)}`,
  };
}

/** Why a formula of a new row is not written: its reference `t` names a `+ |` line that adds no row; null if none. */
function namesLeftOut(r: Omit<Read, "keep">, e: NewCell, t: Ref, own: Run): NewFormula | null {
  const n = numbersOf(t, own.axis).find((x) => inRun(x, own) && nthOf(x, own) === null);
  if (n === undefined) return null;
  return {
    kind: "deleted",
    problem: `${r.src.slice(t.start, t.end)} in ${e.value} names new ${lineWord(own.axis, n)}, whose line this save does not write`,
    expected: "write it again once that row is in, by the cells it reads as the folder then shows them",
  };
}

/**
 * A formula typed on a line of the lines an insert adds, as the save writes it at `at` once its inserts are made: a
 * reference to those lines by their own numbers or letters names the new lines, every other names lines as laid out.
 * `run` is a `+ |` line's rows, which no insert line names. null when it cannot be read.
 */
export function newLineFormula(
  model: WorkbookModel,
  edits: readonly SheetEdit[],
  e: NewCell,
  at: string,
  run?: Run,
): NewFormula | null {
  const moves = movesOf(model, edits);
  const m = moves.get(e.sheet);
  const own =
    run ??
    runsOf(m?.edits ?? []).find((x) => x.axis === e.under.axis && x.after === e.under.after);
  const t = tokenizeFormula(e.value.replace(/^=/u, ""));
  if (m === undefined || own === undefined || !t.ok) return null;
  const refs = t.tokens.list.filter((k): k is Ref => k.kind === "ref" && ownSheet(k, m.sheet.name));
  const save = placeIn(m.edits, [own]);
  const read = { model, moves, m, src: t.tokens.text };
  const keep: Kept[] = [];
  for (const k of refs) {
    if (!numbersOf(k, own.axis).some((n) => inRun(n, own))) continue;
    const text = renumbered(k, save);
    if (text === null) return namesLeftOut(read, e, k, own) ?? namesDeleted(read, e, k);
    keep.push([k, text]);
  }
  const text = asLeft(read.src, m.sheet.key, keep, model, moves);
  if (text === null) {
    const gone = refs.find((k) => renumbered(k, placeIn(m.edits, [])) === null);
    return gone === undefined ? null : namesDeleted(read, e, gone);
  }
  const formula = `=${text}`;
  const said = refs.flatMap((k) => readingNote({ ...read, keep }, e, at, formula, k, own) ?? []);
  return { kind: "written", formula, said };
}

/**
 * A formula, without its `=`, of a new line the folder keeps, each row and column of its own sheet that it names where
 * `to` says the folder now has it; null where `to` has one nowhere, or where the formula cannot be read.
 */
export function keptFormula(formula: string, sheet: string, to: Place): string | null {
  const t = tokenizeFormula(formula);
  if (!t.ok) return null;
  let out = formula;
  for (const k of t.tokens.list.toReversed()) {
    if (k.kind !== "ref" || !ownSheet(k, sheet)) continue;
    const text = renumbered(k, to);
    if (text === null) return null;
    out = `${out.slice(0, k.start)}${text}${out.slice(k.end)}`;
  }
  return out;
}
