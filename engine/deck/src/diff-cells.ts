// A table's cell colours on its line: `cell fills` and `cell text` name a cell's own fill and its words' colour by its
// anchor, or a row's by `row 2` (table-entries.ts), each as drawn (`808080 (bg2)` is a theme colour). A changed or new
// entry sets that cell's, or each cell of the row the line does not name on its own, and a colour alone or after `all`
// each cell the line names in no other entry, as PowerPoint's shading and font colour set them:
// a theme colour such as accent1 or six hex digits, and for a fill `none`. A cell the save adds takes its row's with its
// add (addedColours, diff-table.ts); one of a row moved here from another table that the line names by its anchor is set
// where it is, before the move, which keeps its cells' looks; a cell of a row moved out or deleted takes its colour with
// it, so its entry's going asks for nothing.
import { colourOf, type PieceNode, plainOf } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import type { CellBase } from "./diff-table.ts";
import { ALL, isNamed, numbered, rowIn, rowsNow, sameRows, type Entries, type TableSides } from "./table-entries.ts";

interface Target {
  readonly anchor: string;
  readonly slide: string;
}

/** The cells of rows moved into a table from another, with their words. */
export interface Moves {
  readonly into: ReadonlyMap<string, string>;
}

/** The rows moved into table `t`: `cells` the base's cells, `now` the table each cell's row line is under now. */
export function movesOf(
  t: string,
  cells: ReadonlyMap<string, CellBase>,
  now: ReadonlyMap<string, string>,
): Moves {
  const into = new Map<string, string>();
  for (const [a, under] of now) {
    const was = cells.get(a);
    if (was !== undefined && was.table !== under && under === t) into.set(a, was.text);
  }
  return { into };
}

export const KINDS = [
  { key: "fill", fact: "cell fills ", words: "filled with" },
  { key: "color", fact: "cell text ", words: "words set to" },
] as const;

/** A cell of the table as its lines now stand, by its row's place; `added`: the save makes it, or moves its row here. */
interface Cell {
  readonly row: number;
  readonly anchor: string | null;
  readonly expect: string;
  readonly added: boolean;
}

function cellsNow(sides: Sides): Cell[] {
  const was = new Map(sides.base.rows.flatMap((r) => r.cells.map((x) => [x.anchor, x.text] as const)));
  const into = sides.moves.into;
  return rowsNow(sides.base.rows, sides.now.rows).flatMap((r, row) =>
    r.cells.flatMap(({ anchor }) => {
      const text = anchor === null ? "" : (was.get(anchor) ?? into.get(anchor));
      return text === undefined ? [] : [{ row, anchor, expect: wordsOf(text), added: anchor === null || into.has(anchor) }];
    }),
  );
}

/**
 * The cells an entry names: its cell, each cell of its row the entries do not name on their own, or for `all` those no
 * other entry names, and where each is named, those named by one that stood.
 */
function cellsOf(cells: readonly Cell[], key: string, had: Entries, is: Entries): Cell[] {
  const row = rowIn(key);
  if (row !== null) return cells.filter((c) => c.row === row && !is.has(`{${c.anchor ?? ""}}`));
  if (key !== ALL) return cells.filter((c) => `{${c.anchor ?? ""}}` === key);
  const but = (named: Entries): Cell[] => cells.filter((c) => !isNamed(named, c.row + 1, `{${c.anchor ?? ""}}`));
  const rest = but(is);
  return rest.length > 0 ? rest : but(new Map([...is].filter(([k, v]) => had.get(k) !== v)));
}

/** A cell's words a target's expect names: its first paragraph's (` ¶ ` parts them on its line), to a line break. */
export const wordsOf = (text: string): string =>
  plainOf((text.split(" ¶ ")[0] ?? "").split("↵")[0] ?? "");

/** The entries the line dropped, less a cell whose row the line now names whole. */
function goneOf(cells: readonly Cell[], had: Entries, is: Entries): string[] {
  const rowOf = (key: string): string => `row ${(cells.find((c) => `{${c.anchor ?? ""}}` === key)?.row ?? -1) + 1}`;
  return [...had.keys()].filter((k) => !is.has(k) && !is.has(ALL) && !(k.startsWith("{") && is.has(rowOf(k))));
}

/** An entry's cells and what they are set to, as the receipt says it: `row 2 words set to FFFFFF`. */
export const cellsSaid = (name: string, kind: (typeof KINDS)[number], colour: string | null): string =>
  `${name === ALL ? `all its cells${kind.key === "color" ? "'" : ""}` : name} ${kind.words} ${colour ?? "none"}`;

/** The colour an entry sends: its first word as a colour, or null for a fill's `none`; undefined when it is neither. */
export function colourSent(key: "fill" | "color", value: string): string | null | undefined {
  const first = value.split(" ")[0] ?? "";
  if (key === "fill" && first === "none") return null;
  return colourOf(first) ?? undefined;
}

/** What the entry `key` names where the table has no such cell or row. */
const noneSuch = (key: string, table: string, rows: number): string =>
  rowIn(key) === null ? `${key} is no cell of {${table}}` : `${key} is no row of {${table}}, which has ${rows} by the lines under it`;

/** One kind's changed entries as deck.style ops on the cells they name that stand. */
function kindChanges(
  at: At,
  t: Target,
  sides: Sides,
  kind: (typeof KINDS)[number],
  problems: Problem[],
): Change[] {
  const read = numbered(sides, kind.fact);
  if ("bad" in read) {
    problems.push({
      at,
      why: `${q(read.bad)} names no cell: write \`row 2 accent1\` or \`{anchor} RRGGBB\` after \`${kind.fact.trim()}\``,
    });
    return [];
  }
  const { had, is } = read;
  const now = cellsNow(sides);
  const gone = goneOf(now, had, is);
  if (gone.length > 0)
    problems.push({
      at,
      why: `a save sets a cell's colour and takes none away, so ${gone.join(", ")} stays: write the colour it should have`,
    });
  // A cell no longer named on its own takes its row's colour, which an unchanged row entry sends to it alone.
  const unnamed = new Set([...had.keys()].filter((k) => k.startsWith("{") && !is.has(k)));
  return [...is].flatMap(([key, value]) => {
    const same = had.get(key) === value;
    const named = cellsOf(now, key, had, is).filter((c) => !same || unnamed.has(`{${c.anchor ?? ""}}`));
    if (named.length === 0) {
      if (!same) problems.push({ at, why: noneSuch(key, t.anchor, sides.now.rows.length) });
      return [];
    }
    const colour = colourSent(kind.key, value);
    if (colour === undefined) {
      problems.push({
        at,
        why: `${q(value)} is no colour: write six hex digits, or a theme colour such as accent1`,
      });
      return [];
    }
    const cells = named.flatMap(({ anchor, expect, added }) =>
      anchor === null || (added && !key.startsWith("{")) ? [] : [{ anchor, expect }],
    );
    if (cells.length === 0) return [];
    const op = { set: { [kind.key]: colour }, targets: cells, departure: true };
    const what = `{${t.anchor}} ${cellsSaid(key, kind, colour)}`;
    const set = change(at, what, "deck.style", op, cells.map((c) => c.anchor), t.slide);
    // A cell moving here is set where it is, so it goes only with its row's move (waits.ts).
    const moving = cells.flatMap((c) => (sides.moves.into.has(c.anchor) ? [c.anchor] : []));
    return [moving.length > 0 ? { ...set, waits: moving } : set];
  });
}

/** A table's line in the base and now, and the moves of its rows. */
interface Sides extends TableSides {
  readonly moves: Moves;
}

const entryText = (p: PieceNode, fact: string): string | undefined => p.facts.find((f) => f.startsWith(fact));

/** The changes of a table line's cell colours. */
export function cellColourChanges(at: At, t: Target, sides: Sides, problems: Problem[]): Change[] {
  const { base, now } = sides;
  const asIs = sameRows(base.rows, now.rows) && KINDS.every((k) => entryText(base, k.fact) === entryText(now, k.fact));
  if (base.rows.length === 0 || asIs) return [];
  return KINDS.flatMap((k) => kindChanges(at, t, sides, k, problems));
}

/** The fill and words' colour a table's line gives a cell the save adds, `none` for no fill; absent: it names none. */
export interface Asked {
  readonly fill?: string;
  readonly color?: string;
}

/** What the table's line gives a cell it adds in row `row`, from 0, by the row's entry or that of them all; `anchor`: a moved cell's. */
export function addedColours(sides: TableSides): (row: number, anchor: string | null) => Asked {
  const read = KINDS.map((kind) => ({ kind, entries: numbered(sides, kind.fact) }));
  return (row, anchor) =>
    Object.fromEntries(
      read.flatMap(({ kind, entries: e }) => {
        if ("bad" in e || (anchor !== null && e.is.has(`{${anchor}}`))) return [];
        const key = [`row ${row + 1}`, ALL].find((k) => e.is.has(k)) ?? "";
        const value = e.is.get(key);
        const colour = value === undefined || e.had.get(key) === value ? undefined : colourSent(kind.key, value);
        return colour === undefined ? [] : [[kind.key, colour ?? "none"] as const];
      }),
    );
}
