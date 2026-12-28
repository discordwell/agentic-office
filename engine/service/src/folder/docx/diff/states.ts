// The look a cell takes with its words where a table's looks go with them (contracts/states): a cell whose state the
// save changes, and each cell of a new row, takes the fill and the words' look that word has in the table as the base
// holds it, in a row this save deletes too, as if its line had written them. A fill its line gives the cell, or a look
// it gives the words, stays the line's own.
import type { InlineToken, Mark, PendingChange } from "@agentic-office/contracts";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import {
  renamed,
  standsAs,
  wordOf,
  type StateColumn,
} from "@agentic-office/contracts/states";
import type { StateLeft } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { shortWords } from "../../results/face-words.ts";
import type { BaseEntry, BaseView } from "./base.ts";
import type { Collect } from "./collect.ts";
import type { RowLine } from "./line.ts";
import type { Entry } from "./seq.ts";
import { cellAt, fillAt, lineOf, lookKey, textAt } from "./state-cells.ts";
import { statesOf, type StateRow, type States } from "./state-rows.ts";

type Tokens = readonly InlineToken[];

/** Whether a line gives a cell's words a look of their own: one the cell had not. */
const dressed = (now: Tokens, was: Tokens): boolean => {
  const had = new Set(["", ...was.map(lookKey)]);
  return now.some((t) => !had.has(lookKey(t)));
};

type Text = Extract<InlineToken, { t: "text" }>;
const textsOf = (p: Tokens): Text[] => p.flatMap((t) => (t.t === "text" && t.text.trim() !== "" ? [t] : []));
const oneLook = (p: Tokens): boolean => new Set(textsOf(p).map(lookKey)).size === 1;
const inWords = (t: Text): boolean => /[\p{L}\p{N}]/u.test(t.text);

/**
 * The words of a cell in the look of the cell `as` with the same word: its own texts, its one look on all of them, or,
 * where a symbol there has a look of its own ("● Late"), that on the symbols before the words and its words' on them.
 */
export function inLookOf(now: Tokens, as: Tokens): Tokens {
  if (tokensMatchText(now) === tokensMatchText(as)) return as;
  const theirs = textsOf(as);
  const one = oneLook(as) ? theirs[0] : undefined;
  const [sign, words] = [one ?? theirs.find((t) => !inWords(t)), one ?? theirs.find(inWords)];
  if (sign === undefined || words === undefined) return now;
  return now.flatMap((t): InlineToken[] => {
    if (t.t !== "text") return [t];
    const [, before = "", after = ""] = /^([^\p{L}\p{N}]*)(.*)$/su.exec(t.text) ?? [];
    const parts = one === undefined ? [[before, sign] as const, [after, words] as const] : [[t.text, one] as const];
    const { look: _own, ...bare } = t;
    return parts.flatMap(([text, like]) =>
      text === ""
        ? []
        : [{ ...bare, text, marks: like.marks, ...(like.look === undefined ? {} : { look: like.look }) }],
    );
  });
}

/** The marks every body cell of column `k` has on all its words, as where each state is bold whatever its colour. */
function sharedMarks(s: States, k: number): readonly Mark[] {
  const texts = s.rows
    .flatMap((r) => (r.key === undefined ? (r.line.cells[k] ?? []) : []).flat())
    .flatMap((t) => (t.t === "text" && t.text.trim() !== "" ? [t.marks] : []));
  return (texts[0] ?? []).filter((m) => texts.every((marks) => marks.includes(m)));
}

const marked = (paras: readonly Tokens[], marks: readonly Mark[]): Tokens[] =>
  paras.map((p) =>
    p.map((t) => (t.t === "text" && t.marks.length === 0 ? { ...t, marks } : t)),
  );

/** One row line's cells as they take their states' looks: its fills and words, and for a new row each cell's row. */
interface Dress {
  readonly fills: (string | null)[];
  readonly cells: (readonly Tokens[])[];
  readonly like: (AnchorId | "plain" | null)[];
}

/** Cell `k` of a row the table has in the look of `as`'s, but where its line gives it one. */
function dressOld(d: Dress, was: RowLine, k: number, as: RowLine, col: StateColumn): void {
  if (col.fill) d.fills[k] = fillAt(as, k);
  const [now, old, like] = [d.cells[k] ?? [], was.cells[k] ?? [], as.cells[k] ?? []];
  const [one, had, its] = [now[0], old[0], like[0]];
  if (!col.words || now.length !== 1 || like.length !== 1) return;
  if (one !== undefined && its !== undefined && !dressed(one, had ?? [])) d.cells[k] = [inLookOf(one, its)];
}

/** What the save says of a row's state, and where it stands in another state's colour. */
interface Told {
  readonly said: string;
  readonly left?: StateLeft;
}

/** What a cell's look is, in the receipt's words: its fill, else its words' colour. */
function lookSaid(r: RowLine, k: number, col: StateColumn): string {
  const { fill, ink } = cellAt(r, k) ?? { fill: "", ink: "" };
  if (col.fill) return fill === "" ? "has no fill" : `is shaded ${fill}`;
  return ink === "" ? "has no colour of its own" : `is in colour ${ink}`;
}

const firstWords = (r: RowLine): string => r.cells.map((_, k) => textAt(r, k).trim()).find((t) => t !== "") ?? "";
/** The row a look is from, by its first words. */
const rowSaid = (r: RowLine): string => `"${shortWords(firstWords(r)) ?? ""}"`;

/** A row that shows a state's look, and whether it still says that state after the save. */
interface Shows {
  readonly row: StateRow;
  readonly still: boolean;
}

/** The row whose look a cell of `word` takes: one that says it after the save too, else one that did; none without. */
function shows(s: States, col: StateColumn, word: string): Shows | undefined {
  const says = (r: RowLine | undefined): boolean =>
    r !== undefined && wordOf(textAt(r, col.by)) === word;
  const first = s.rows[col.rows.get(word) ?? -1];
  const still = s.rows.find((r) => r.anchor !== null && says(r.line) && says(s.now.get(r.anchor)));
  const row = still ?? first;
  return row === undefined ? undefined : { row, still: still !== undefined || row.key !== undefined };
}

/** What the save says of a row's state: the look its cells took with it, or that no row has one for it. */
function said(s: States, col: StateColumn, k: number, word: string, as: Shows | undefined): string {
  const row = s.columns.filter((c) => c?.by === col.by).length > 1;
  const what = row ? `the row of "${word}"` : `"${word}"`;
  if (as === undefined)
    return `${what} has no ${col.fill ? "fill" : "colour of its own"}, since no other row of the table says it: ${col.fill ? "[shaded RRGGBB]" : "[words]{colour RRGGBB}"} on its line gives it one`;
  const { line, key } = as.row;
  return `${what} ${lookSaid(line, k, col)}, as ${key ?? `the row of ${rowSaid(line)} ${as.still ? "is" : "was"}`}`;
}

/** Another author's pending change of a cell's look in the row, which a fill written on it would alter. */
const theirs = (e: Entry): PendingChange | undefined =>
  e.base?.block.kind === "row"
    ? e.base.block.pending.find((p) => p.kind === "cell_format" && !p.yours)
    : undefined;

/** What the save says of a cell that keeps its look while another author's change of it is pending. */
function heldSaid(word: string, by: PendingChange, as: StateRow, k: number): string {
  const fill = fillAt(as.line, k);
  const line = fill === null ? "take its [shaded …] off the line" : `write [shaded ${fill}] on the line`;
  return `"${word}" keeps the fill its cell had, since ${by.author}'s change of it is pending: accept or reject that on its ↳ line and save, then ${line}`;
}

/** The text of the state that cell `k`'s look goes with, where the save changes it. */
function turned(line: RowLine, was: RowLine | null, k: number, col: StateColumn): string | null {
  if (line.above?.[k] === true) return null;
  const text = textAt(line, col.by).trim();
  return was !== null && wordOf(text) === wordOf(textAt(was, col.by)) ? null : text;
}

/** The fill the line gives cell `k` itself, "none" too: one it had not. */
function typedFill(line: RowLine, was: RowLine | null, k: number): string | null {
  const fill = line.fills?.[k] ?? null;
  return fill === (was?.fills?.[k] ?? null) ? null : fill;
}

/**
 * The state whose look cell `k` takes, given `word`: its own; where its line gives it a fill it had not, its own only if
 * that is its fill, and else, in a new row, the state whose fill it is, whose words' look goes on that fill.
 */
function dressing(line: RowLine, was: RowLine | null, k: number, col: StateColumn, word: string): string | null {
  const typed = typedFill(line, was, k);
  if (typed === null) return word;
  if (!col.fill) return null;
  if (col.looks.get(word) === typed) return word;
  return was !== null ? null : ([...col.looks].find(([, look]) => look === typed)?.[0] ?? null);
}

/** Cell `k` of a row the save adds in the look of `as`'s, or in none where no row has its word. */
function dressNew(d: Dress, s: States, k: number, as: StateRow | undefined, col: StateColumn): void {
  if (col.fill) d.fills[k] = (as === undefined ? null : fillAt(as.line, k)) ?? "none";
  if (!col.words) return;
  const [now, like] = [d.cells[k] ?? [], as?.line.cells[k] ?? []];
  const [one, its] = [now[0], like[0]];
  // The insert gives a cell's words the look of another row's first ones: any other look goes on the words here.
  const own = as === undefined || as.anchor === null || (its !== undefined && !oneLook(its));
  d.like[k] = own ? "plain" : as.anchor;
  const alone = now.length === 1 && like.length === 1 && one !== undefined && its !== undefined;
  if (own) d.cells[k] = marked(alone ? [inLookOf(one, its)] : now, sharedMarks(s, k));
}

/** A state left in the colour of another, `look`, as its row's line has it now; null where it is not. */
function inAnothers(s: States, col: StateColumn, text: string, look: string, was: RowLine | null): Omit<StateLeft, "row"> | null {
  const word = wordOf(text);
  const had = was === null ? null : wordOf(textAt(was, col.by));
  const other = standsAs(col, look, word, had);
  const from = other === null ? undefined : shows(s, col, other);
  if (other === null || from === undefined || (other === had && renamed(namesOf(s, col), other, word))) return null;
  const its = col.looks.get(word);
  const write = (hex: string): string => (col.fill ? `[shaded ${hex}] on its line` : `[words]{colour ${hex}} on its line`);
  const own =
    its === undefined
      ? `${write("RRGGBB")} gives it a colour of its own`
      : its === ""
        ? "taken off its line, it stands plain as its own do"
        : `${write(its)} gives it its own`;
  const whose = `"${textAt(from.row.line, col.by).trim()}"`;
  return { words: text, look, seen: `stands in ${look}, which ${from.still ? "is" : "was"} ${whose} in this table`, fix: own };
}

/** Each row's state in column `col.by` before the save and after it, of the rows it keeps. */
const namesOf = (s: States, col: StateColumn): [string, string][] =>
  s.rows.flatMap((r) => {
    const now = r.anchor === null ? undefined : s.now.get(r.anchor);
    return now === undefined ? [] : [[wordOf(textAt(r.line, col.by)), wordOf(textAt(now, col.by))]];
  });

/**
 * The row's line in its states' looks, and what the save says of them, by the column of the state; with `asIs`, in the
 * looks its line gives it.
 */
function dress(e: Entry, s: States, asIs: boolean): Dress & { readonly said: ReadonlyMap<number, Told> } {
  const line = e.line as RowLine;
  const was = (e.base?.line ?? e.from?.line ?? null) as RowLine | null;
  const d: Dress = {
    fills: line.cells.map((_, k) => line.fills?.[k] ?? null),
    cells: [...line.cells],
    like: line.cells.map(() => null),
  };
  const told = new Map<number, Told>();
  if (!asIs) s.columns.forEach((col, k) => {
    const text = col === null ? null : turned(line, was, k, col);
    const state = col === null || text === null ? null : dressing(line, was, k, col, wordOf(text));
    if (col === null || text === null || state === null) return;
    const from = shows(s, col, state);
    const as = from?.row;
    if (as === undefined && (was !== null || !col.sure)) return;
    const other = col.fill ? theirs(e) : undefined;
    if (other !== undefined && as !== undefined) {
      told.set(col.by, { said: heldSaid(text, other, as, k) });
      return;
    }
    // A state whose own line gives it a fill is said only where that is another's.
    if (text !== "" && typedFill(line, was, k) === null && (k === col.by || !told.has(col.by)))
      told.set(col.by, { said: said(s, col, k, text, from) });
    if (e.base === null) dressNew(d, s, k, as, col);
    else if (as !== undefined) dressOld(d, lineOf(e.base), k, as.line, col);
  });
  s.columns.forEach((col, k) => {
    const text = col === null || told.has(col.by) ? null : turned(line, was, k, col);
    const now = text === null ? null : cellAt({ ...line, cells: d.cells, fills: d.fills }, k);
    if (col === null || text === null || now === null) return;
    const left = inAnothers(s, col, text, col.fill ? now.fill : now.ink, was);
    if (left !== null)
      told.set(col.by, { said: `"${text}" ${left.seen}: ${left.fix}`, left: { ...left, row: firstWords(line) } });
  });
  return { ...d, said: told };
}

/**
 * Puts each row line whose state the save changes or adds in that state's look; with `onlyAsked`, those it adds alone,
 * and a row whose state changes is only told of where it stands in another's look.
 */
export function dressStates(
  view: BaseView,
  rows: readonly Entry[],
  base: readonly BaseEntry[],
  out: Collect,
  onlyAsked = false,
): void {
  const width = base[0] === undefined ? 0 : lineOf(base[0]).cells.length;
  const whole = (e: Entry): boolean => (e.line as RowLine).cells.length === width;
  // A column the save adds or deletes leaves each row's cells at other places.
  if (!rows.every((e) => e.base === null || whole(e))) return;
  const now = rows.flatMap((e) => (e.base === null ? [] : [[e.base.anchor, e.line as RowLine] as const]));
  const states = statesOf(view, base, new Map(now));
  if (states === null) return;
  for (const e of rows) {
    if (e.refused || !whole(e)) continue;
    const line = e.line as RowLine;
    const d = dress(e, states, onlyAsked && e.base !== null);
    if (d.cells.some((c, k) => c !== line.cells[k] || d.fills[k] !== (line.fills?.[k] ?? null)))
      e.line = { ...line, cells: d.cells, fills: d.fills };
    if (e.base === null && d.like.some((l) => l !== null)) e.cellsLike = d.like;
    out.notes.push(...[...d.said.values()].map((told) => ({ note: "state_look" as const, at: e.line.at, ...told })));
  }
}
