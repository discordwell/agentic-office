// What the looks of a table's cells say of their words: in a column whose words each have one look and two of them a
// colour of their own (Red, Amber and Green, each filled), a cell's look is its word's, so a cell given another word
// takes the look that word has. The cells of other columns may go with such a word too, as where a whole row is in its
// state's colour. A Word table, a sheet and a deck's table read their cells by the same words here.

/** A cell's words as a state: its folder's bold marks, a symbol before or after them and their case left out. */
export const wordOf = (text: string): string => {
  const words = text.replace(/\*+/gu, "").trim();
  const bare = words.replace(/^[\p{So}\uFE0F\s]+|[\p{So}\uFE0F\s]+$/gu, "");
  return (bare === "" ? words : bare).toLowerCase();
};

/** A figure, a date or a share: its colour says how much, which another figure's cannot. */
export const isFigure = (word: string): boolean => /^[^\p{L}]*\d/u.test(word);

/** Whether a cell's new words hold its old ones whole: "Amber, late" says still what "Amber" did. */
export const holds = (words: string, word: string): boolean =>
  word !== "" && ` ${words.replace(/[^\p{L}\p{N}]+/gu, " ")} `.includes(` ${word} `);

/** One body cell: its word (wordOf), its own fill and its words' own colour, "" for none, and their whole look as a key. */
export interface StateCell {
  readonly word: string;
  readonly fill: string;
  readonly ink: string;
  readonly words: string;
}
type Rows = readonly (readonly (StateCell | null)[])[];

/** What the looks of one column's cells go with. */
export interface StateColumn {
  /** The column whose words they go with: its own, or that of its rows' states. */
  readonly by: number;
  /** The first row that shows each word's look. */
  readonly rows: ReadonlyMap<string, number>;
  /** A word stands on two rows: the looks are the words' for sure, and a word no row has has none. */
  readonly sure: boolean;
  /** Its cells' fills differ, and go with the words. */
  readonly fill: boolean;
  /** Its words' looks differ. */
  readonly words: boolean;
  /** Each word's fill, or, where the fills do not differ, its words' colour; "" for none. */
  readonly looks: ReadonlyMap<string, string>;
}

/** Column `c`'s look `part` for each word of column `k`; null where a word has two. */
function byWord(rows: Rows, k: number, c: number, part: "fill" | "ink"): Map<string, string> | null {
  const out = new Map<string, string>();
  for (const row of rows) {
    const [key, cell] = [row[k], row[c]];
    if (key == null || cell == null || key.word === "") continue;
    const had = out.get(key.word);
    if (had !== undefined && had !== cell[part]) return null;
    out.set(key.word, cell[part]);
  }
  return out;
}

/** Whether two words at least each have a colour of their own. */
const colours = (by: ReadonlyMap<string, string> | null): boolean =>
  by !== null && new Set([...by.values()].filter((v) => v !== "")).size > 1;

const differ = (values: readonly (string | undefined)[]): boolean => new Set(values).size > 1;

function goes(rows: Rows, k: number, c: number): StateColumn | null {
  const fills = byWord(rows, k, c, "fill");
  const inks = colours(fills) ? null : byWord(rows, k, c, "ink");
  if (inks !== null ? !colours(inks) : !colours(fills)) return null;
  const at = new Map<string, number>();
  let sure = false;
  rows.forEach((row, i) => {
    const word = row[k]?.word ?? "";
    if (word === "" || row[c] == null) return;
    if (at.has(word)) sure = true;
    else at.set(word, i);
  });
  if (!sure && [...at.keys()].some(isFigure)) return null;
  const cells = rows.flatMap((r) => r[c] ?? []);
  const fill = fills !== null && differ([...fills.values()]);
  const looks = (fill ? fills : inks) ?? new Map<string, string>();
  return { by: k, rows: at, sure, fill, words: differ(cells.map((x) => x.words)), looks };
}

/** Rows shaded by turns, each in one of two fills: stripes, which say nothing of a word. */
function striped(rows: Rows): boolean {
  const fills = rows.map((r) => [...new Set(r.flatMap((x) => (x === null ? [] : [x.fill])))]);
  return (
    rows.length > 2 &&
    fills.every((f, i) => f.length === 1 && (i < 2 || f[0] === fills[i - 2]?.[0])) &&
    fills[0]?.[0] !== fills[1]?.[0]
  );
}

/**
 * What the looks of each column go with, null where they go with no words: its own words, else those of the column of
 * its rows' states, the one with the fewest words, the last of equals. `cells`: the body rows', null for one that is
 * merged into another.
 */
export function stateColumns(cells: Rows): (StateColumn | null)[] {
  const rows = striped(cells) ? cells.map((r) => r.map((x) => x && { ...x, fill: "" })) : cells;
  const places = [...Array(Math.max(0, ...rows.map((r) => r.length))).keys()];
  const plain = places.filter((k) => !rows.some((r) => isFigure(r[k]?.word ?? "")));
  const coloured = (c: number): boolean =>
    (["fill", "ink"] as const).some((part) => new Set(rows.flatMap((r) => r[c]?.[part] || [])).size > 1);
  return places.map((c) => {
    if (!coloured(c)) return null;
    const own = goes(rows, c, c);
    if (own?.sure === true) return own;
    const beside = plain
      .flatMap((k) => (k === c ? [] : (goes(rows, k, c) ?? [])))
      .filter((s) => s.sure)
      .sort((a, b) => a.rows.size - b.rows.size || b.by - a.by);
    return beside[0] ?? own;
  });
}

const spaced = (words: string): string => ` ${words.replace(/[^\p{L}\p{N}]+/gu, " ").trim()} `;

/** Whether one of two states starts with the other: "Amber, late" says still what "Amber" did, and "Not done" not what "Done" did. */
const saysStill = (a: string, b: string): boolean =>
  spaced(a).startsWith(spaced(b)) || spaced(b).startsWith(spaced(a));

/**
 * The state whose colour a cell of column `col` stands in, `look`, where its own state is another, `word`; null where
 * the colour is its own, or no state's. `was`: the state it had before the save; null for a new row's.
 */
export function standsAs(col: StateColumn, look: string, word: string, was: string | null): string | null {
  if (!col.sure || look === "" || word === "" || isFigure(word) || col.looks.get(word) === look) return null;
  const theirs = [...col.looks].flatMap(([w, l]) => (l === look ? [w] : []));
  const other = was !== null && theirs.includes(was) ? was : theirs[0];
  return other === undefined || saysStill(word, other) ? null : other;
}

/** Whether the save gives state `was` the new name `word` on every row that stays, two at least. `states`: each row's before and after. */
export function renamed(states: readonly (readonly [string, string])[], was: string, word: string): boolean {
  const had = states.filter(([w]) => w === was);
  return had.length > 1 && had.every(([, now]) => now === word);
}

/** What a new column beside one whose cells' looks go with a state takes in place of its neighbour's looks. */
export interface BesideState {
  /** The neighbour's: a new cell with a word of it takes that word's look. */
  readonly own: StateColumn;
  /** The nearest column whose cells' looks go with no words, whose fill the other new cells take; null where none is. */
  readonly plain: number | null;
}

/**
 * What a new column beside column `k`, on its side `side`, takes; null where it takes its neighbour's looks: they go
 * with no words, or the new column goes in among cells that all show the one state of their row.
 */
export function besideState(columns: readonly (StateColumn | null)[], k: number, side: 1 | -1): BesideState | null {
  const own = columns[k] ?? null;
  if (own === null) return null;
  const next = columns[k + side];
  const across = next === undefined ? columns.every((c) => c?.by === own.by) : next?.by === own.by;
  if (across) return null;
  const far = (c: number): number => Math.abs(c - k) - (Math.sign(c - k) === side ? 0.5 : 0);
  const plain = [...columns.keys()].filter((c) => columns[c] === null).sort((a, b) => far(a) - far(b));
  return { own, plain: plain[0] ?? null };
}
