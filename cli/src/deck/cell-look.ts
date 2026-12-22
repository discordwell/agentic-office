// The colours a table's cell takes when its words change: in a column whose cells' colours go with their words
// (states.ts), those of a cell holding its new word, in the table as the base held it, or in another table of the
// deck, else none of its own, which the receipt says, with the colours it had and the line that puts them back. Where
// each row is one colour, the row follows. A cell keeps its colours where its line names others for it, where no cell
// holds its new word and its old word stood on it alone, as a heading or a row's name does, where its new words hold
// the old (Amber, late) and where the save renames the state: every cell of the word changed to one new word, wherever
// more than one stays, under a new heading, or in a table most of whose words change, as in a translation.
import { matchText } from "@agentic-office/contracts/marks";
import { change, q, type At, type Change } from "./change.ts";
import { keyColumn, tintSaid, whereSaid } from "./row-look.ts";
import { bodyOf, hasHeader, isFigure, rowWide, statesOf, wordOf, wordsNow, type Cell, type CodedColumn, type Sides, type Tint } from "./states.ts";

/** A cell whose words the save changes: its anchor, its row's line, and its words before and after. */
export interface Reworded {
  readonly at: At;
  readonly anchor: string;
  readonly before: string;
  readonly after: string;
}

interface Table extends Sides {
  readonly slide: string;
  readonly others: readonly CodedColumn[];
}

const NONE: Tint = { fill: null, ink: null };
const colourOf = (x: Cell): string => `${x.tint.fill ?? ""}|${x.tint.ink ?? ""}`;
const coloured = (x: Cell): boolean => x.tint.fill !== null || x.tint.ink !== null;

/**
 * Whether the colours are the words' for sure: two colours at least, a word on two cells, or every cell coloured. One
 * cell marked among words that each stand once is a mark on that cell, which its new words keep.
 */
function sure(states: readonly Cell[]): boolean {
  const marks = states.filter(coloured);
  return (
    !marks.some((x) => isFigure(x.word)) &&
    (new Set(marks.map(colourOf)).size > 1 ||
      new Set(states.map((x) => x.word)).size < states.length ||
      marks.length === states.length)
  );
}

const holds = (a: string, b: string): boolean => b !== "" && ` ${a.replace(/[^\p{L}\p{N}]+/gu, " ")} `.includes(` ${b} `);

/** Whether more than half of the table's cells with words, its header's too, have others now. */
function rewritten({ piece, now }: Sides): boolean {
  const said = wordsNow(now.rows);
  const cells = piece.rows.flatMap((r) => r.cells).filter((x) => /\p{L}/u.test(x.text));
  const others = cells.filter((x) => said.has(x.anchor ?? "") && wordOf(said.get(x.anchor ?? "") ?? "") !== wordOf(x.text));
  return others.length * 2 > cells.length;
}

/** The new word of each word of a column that the save renames, `cells` the column's of the rows that stay. */
function renames(t: Table, cells: readonly { readonly was: string; readonly is: string }[], c: number, known: ReadonlySet<string>): Set<string> {
  const to = new Map<string, Set<string>>();
  for (const x of cells) to.set(x.was, (to.get(x.was) ?? new Set()).add(x.is));
  const head = hasHeader(t.piece) ? t.piece.rows[0]?.cells[c] : undefined;
  const headNow = wordsNow(t.now.rows).get(head?.anchor ?? "");
  const anew = (headNow !== undefined && wordOf(headNow) !== wordOf(head?.text ?? "")) || rewritten(t);
  const out = new Set<string>();
  for (const [was, all] of to) {
    const [is, ...more] = all;
    if (is === undefined || is === was || more.length > 0 || known.has(is)) continue;
    if (anew || cells.filter((x) => x.was === was).length > 1) out.add(was);
  }
  return out;
}

interface Taken {
  readonly x: Reworded;
  /** The cells that take the colours: the reworded one, or its row's where each row is one colour. */
  readonly cells: readonly Cell[];
  /** The cell each takes them of; null for none of its own. */
  readonly like: readonly (string | null)[];
  readonly hit: Cell | undefined;
}

/** What the cells lose where no cell holds the new word, and the line that keeps it. */
function lost(cells: readonly Cell[], x: Reworded): { readonly what: string; readonly then: string } {
  const list = (of: (t: Tint) => string | null): string =>
    cells.flatMap((y) => (of(y.tint) === null ? [] : [`{${y.anchor}} ${of(y.tint) ?? ""}`])).join(", ");
  const [fills, inks] = [list((t) => t.fill), list((t) => t.ink)];
  const { fill, ink } = cells.find((y) => y.anchor === x.anchor)?.tint ?? NONE;
  const had = [fill === null ? "" : `fill ${fill}`, ink === null ? "" : `words' colour ${ink}`].filter((w) => w !== "");
  const facts = [fills === "" ? "" : `cell fills ${fills}`, inks === "" ? "" : `cell text ${inks}`].filter((w) => w !== "");
  return {
    what: `without the ${had.join(" and the ")} it had as ${q(x.before)}: no other cell says ${q(x.after)}`,
    then: `to keep ${had.length > 1 ? "them" : "it"}, write \`${facts.join(" · ")}\` on the table's line`,
  };
}

function coloursTaken(t: Table, { x, cells, like, hit }: Taken): Change[] {
  const said = wordsNow(t.now.rows);
  const what = cells.length > 1 ? `the row of {${x.anchor}}` : `{${x.anchor}}`;
  const none = hit === undefined ? lost(cells, x) : null;
  const now = none?.what ?? (hit === undefined ? "" : `${tintSaid(hit.tint)}, ${whereSaid(hit)}`);
  const then = none === null ? {} : { then: none.then };
  return cells.map((y, i) => {
    const words = (y.anchor === x.anchor ? x.after : (said.get(y.anchor) ?? "")).split(" ¶ ").join(" ");
    const op = { colorCell: y.anchor, expect: matchText(words), like: [like[i] ?? null] };
    const set = change(x.at, `${what} ${now}`, "deck.table", op, [y.anchor], t.slide);
    return { ...set, waits: [x.anchor], ...(i === 0 ? then : { quiet: true }) };
  });
}

/** The column whose words colour a table whose rows are each one colour, or each column whose words colour its cells. */
function columns(t: Table, body: readonly (readonly Cell[])[], wide: boolean): { readonly k: number; readonly states: readonly Cell[] }[] {
  const width = body[0]?.length ?? 0;
  if (wide) {
    const key = keyColumn({ ...t, body }, width);
    return key === null ? [] : [key];
  }
  return [...Array(width).keys()].flatMap((k) => {
    const states = statesOf(t.piece, body, k, t.others);
    return states === null ? [] : [{ k, states }];
  });
}

/** The changes of colour the reworded cells ask. */
export function statesFollowed(t: Table, reworded: readonly Reworded[]): Change[] {
  const body = reworded.length === 0 ? null : bodyOf(t);
  if (body === null) return [];
  const wide = rowWide(body);
  const by = new Map(reworded.map((x) => [x.anchor, x] as const));
  const said = wordsNow(t.now.rows);
  const from = new Map(t.piece.rows.flatMap((r) => r.cells.map((x) => [x.anchor ?? "", wordOf(x.text)] as const)));
  return columns(t, body, wide).flatMap(({ k, states }) => {
    if (!sure(states)) return [];
    const stay = body.flatMap((row) => {
      const a = row[k]?.anchor ?? "";
      const is = by.get(a)?.after ?? said.get(a);
      return is === undefined ? [] : [{ was: from.get(a) ?? "", is: wordOf(is) }];
    });
    const renamed = renames(t, stay, k, new Set(states.map((x) => x.word)));
    const were = body.map((row) => from.get(row[k]?.anchor ?? "") ?? "");
    const keeps = (cell: Cell, word: string): boolean =>
      !coloured(cell) ||
      were.filter((w) => w === cell.word).length < 2 ||
      renamed.has(cell.word) ||
      holds(word, cell.word) ||
      holds(cell.word, word);
    return body.flatMap((row) => {
      const cell = row[k];
      const x = by.get(cell?.anchor ?? "");
      // A cell whose line names its colours is read as the save leaves it (states.ts).
      if (cell === undefined || x === undefined || !cell.was) return [];
      const word = wordOf(x.after);
      const hit = states.find((s) => s.word === word);
      if (hit === undefined && keeps(cell, word)) return [];
      if (hit !== undefined && colourOf(hit) === colourOf(cell)) return [];
      const cells = wide ? row : [cell];
      const as = hit === undefined || hit.of !== null ? undefined : body.find((r) => r[k] === hit);
      const like = cells.map((_, i) => (wide ? as?.[i]?.anchor : undefined) ?? hit?.anchor ?? null);
      return coloursTaken(t, { x, cells, like, hit });
    });
  });
}
