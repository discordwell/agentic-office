// A table's cell colours on its line: `cell fills` and `cell text` name a cell's own fill and its words' colour by its
// anchor, or a row's by `row 2`, each as drawn (`808080 (bg2)` is a theme colour). A changed or new entry sets that
// cell's, or each cell of the row the line does not name on its own, and a colour alone or after `all` each cell the
// line names in no other entry, as PowerPoint's shading and font colour set them:
// a theme colour such as accent1 or six hex digits, and for a fill `none`. A cell of a row moved here from another
// table in the same save is set where it is, before the move, which keeps its cells' looks (diff-table.ts); a cell of
// a row moved out or deleted takes its colour with it, so its entry's going asks for nothing.
import { plainOf, type PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { colourOf } from "./diff-colours.ts";
import type { CellBase } from "./diff-table.ts";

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

const ENTRY = /^(row \d+|\{[a-z0-9]+\}|all) (.+)$/u;
/** The entry of every cell no other one names. */
const ALL = "all";
export const KINDS = [
  { key: "fill", fact: "cell fills ", words: "filled with" },
  { key: "color", fact: "cell text ", words: "words set to" },
] as const;

/** A fact's entries by `row N` or `{anchor}`, or the first entry that names neither. */
export function entriesOf(p: PieceNode, fact: string): Map<string, string> | { readonly bad: string } {
  const out = new Map<string, string>();
  const text = p.facts.find((f) => f.startsWith(fact))?.slice(fact.length) ?? "";
  for (const e of text.split(", ").map((x) => x.trim())) {
    if (e === "") continue;
    const m = ENTRY.exec(e);
    if (m === null && (e === "none" || colourOf(e) !== null)) {
      out.set(ALL, e);
      continue;
    }
    if (m === null) return { bad: e };
    out.set(m[1] ?? "", (m[2] ?? "").trim());
  }
  return out;
}

/** Whether the entry of a cell or of its row, counted from 1, is among a line's. */
export const isNamed = (entries: ReadonlySet<string>, row: number, cell: string | null): boolean =>
  entries.has(`row ${row}`) || (cell !== null && entries.has(cell));

/** The cells an entry for all of them sets: those no other entry names; where each is named, those by one that stood. */
function allCells(sides: Sides, had: ReadonlyMap<string, string>, is: ReadonlyMap<string, string>): CellRef[] {
  const but = (named: ReadonlySet<string>): CellRef[] => [
    ...sides.base.rows.flatMap((r, i) =>
      r.cells.flatMap((c) => (c.anchor === null || isNamed(named, i + 1, `{${c.anchor}}`) ? [] : [{ anchor: c.anchor, expect: wordsOf(c.text) }])),
    ),
    ...[...sides.moves.into].flatMap(([anchor, text]) => (named.has(`{${anchor}}`) ? [] : [{ anchor, expect: wordsOf(text) }])),
  ];
  const rest = but(new Set(is.keys()));
  return rest.length > 0 ? rest : but(new Set([...is].filter(([k, v]) => had.get(k) !== v).map(([k]) => k)));
}

/**
 * The cells an entry names: its cell, of the table or of a row moved into it, or each cell of its row the entries do
 * not name on their own.
 */
function cellsOf(base: PieceNode, key: string, named: ReadonlySet<string>, moves: Moves): CellRef[] {
  const row = /^row (\d+)$/u.exec(key);
  const cells =
    row === null ? base.rows.flatMap((r) => r.cells) : (base.rows[Number(row[1]) - 1]?.cells ?? []);
  const moved = [...moves.into].flatMap(([anchor, text]) =>
    row === null && `{${anchor}}` === key ? [{ anchor, expect: wordsOf(text) }] : [],
  );
  return cells
    .flatMap((c) =>
      c.anchor === null || (row === null ? `{${c.anchor}}` !== key : named.has(`{${c.anchor}}`))
        ? []
        : [{ anchor: c.anchor, expect: wordsOf(c.text) }],
    )
    .concat(moved);
}

/** A cell's words a target's expect names: its first paragraph's (` ¶ ` parts them on its line), to a line break. */
export const wordsOf = (text: string): string =>
  plainOf((text.split(" ¶ ")[0] ?? "").split("↵")[0] ?? "");

interface CellRef {
  readonly anchor: string;
  readonly expect: string;
}

/**
 * The entries the line dropped, less a cell whose row the line now names whole, and less a cell or row whose cells are
 * no longer under the line, deleted or moved out: their colours went with them.
 */
function goneOf(
  sides: Sides,
  had: ReadonlyMap<string, string>,
  is: ReadonlyMap<string, string>,
): string[] {
  const rows = sides.base.rows;
  const keyOf = (c: PieceNode["rows"][number]["cells"][number]): string => `{${c.anchor ?? ""}}`;
  const rowOf = (key: string): string =>
    `row ${rows.findIndex((r) => r.cells.some((c) => keyOf(c) === key)) + 1}`;
  const here = new Set(sides.now.rows.flatMap((r) => r.cells.map(keyOf)));
  const left = (key: string): boolean => {
    const row = /^row (\d+)$/u.exec(key);
    const cells = row === null ? [key] : (rows[Number(row[1]) - 1]?.cells ?? []).map(keyOf);
    return cells.every((c) => !here.has(c));
  };
  return [...had.keys()].filter(
    (k) => !is.has(k) && !is.has(ALL) && !left(k) && !(k.startsWith("{") && is.has(rowOf(k))),
  );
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

/** One kind's changed entries as deck.style ops on the cells they name. */
function kindChanges(
  at: At,
  t: Target,
  sides: Sides,
  kind: (typeof KINDS)[number],
  problems: Problem[],
): Change[] {
  const [was, is] = [entriesOf(sides.base, kind.fact), entriesOf(sides.now, kind.fact)];
  if ("bad" in is) {
    problems.push({
      at,
      why: `${q(is.bad)} names no cell: write \`row 2 accent1\` or \`{anchor} RRGGBB\` after \`${kind.fact.trim()}\``,
    });
    return [];
  }
  const had = "bad" in was ? new Map<string, string>() : was;
  const gone = goneOf(sides, had, is);
  if (gone.length > 0)
    problems.push({
      at,
      why: `a save sets a cell's colour and takes none away, so ${gone.join(", ")} stays: write the colour it should have`,
    });
  const named = new Set([...is.keys()].filter((k) => k.startsWith("{")));
  // A cell no longer named on its own takes its row's colour, which an unchanged row entry sends to it alone.
  const unnamed = new Set([...had.keys()].filter((k) => k.startsWith("{") && !is.has(k)));
  return [...is].flatMap(([key, value]) => {
    const all = key === ALL ? allCells(sides, had, is) : cellsOf(sides.base, key, named, sides.moves);
    const same = had.get(key) === value;
    const cells = same ? all.filter((c) => unnamed.has(`{${c.anchor}}`)) : all;
    if (cells.length === 0) {
      if (!same) problems.push({ at, why: `${key} is no cell of {${t.anchor}}` });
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
    const op = { set: { [kind.key]: colour }, targets: cells, departure: true };
    const what = `{${t.anchor}} ${cellsSaid(key, kind, colour)}`;
    const set = change(at, what, "deck.style", op, cells.map((c) => c.anchor), t.slide);
    // A cell moving here is set where it is, so it goes only with its row's move (waits.ts).
    const moving = cells.flatMap((c) => (sides.moves.into.has(c.anchor) ? [c.anchor] : []));
    return [moving.length > 0 ? { ...set, waits: moving } : set];
  });
}

/** A table's line in the base and now, and the moves of its rows. */
interface Sides {
  readonly base: PieceNode;
  readonly now: PieceNode;
  readonly moves: Moves;
}

/** The changes of a table line's cell colours. */
export function cellColourChanges(at: At, t: Target, sides: Sides, problems: Problem[]): Change[] {
  if (sides.base.rows.length === 0) return [];
  return KINDS.flatMap((k) => kindChanges(at, t, sides, k, problems));
}
