// A table's cell colours on its line: `cell fills` and `cell text` name a cell's own fill and its words' colour by its
// anchor, or a row's by `row 2`, each as drawn (`808080 (bg2)` is a theme colour). A changed or new entry sets that
// cell's, or each cell of the row the line does not name on its own, as PowerPoint's shading and font colour set them:
// a theme colour such as accent1 or six hex digits, and for a fill `none`.
import { plainOf, type PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { colourOf } from "./diff-colours.ts";

interface Target {
  readonly anchor: string;
  readonly slide: string;
}

const ENTRY = /^(row \d+|\{[a-z0-9]+\}) (.+)$/u;
const KINDS = [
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
    if (m === null) return { bad: e };
    out.set(m[1] ?? "", (m[2] ?? "").trim());
  }
  return out;
}

/** The cells an entry names: its cell, or each cell of its row the entries do not name on their own. */
function cellsOf(base: PieceNode, key: string, named: ReadonlySet<string>): CellRef[] {
  const row = /^row (\d+)$/u.exec(key);
  const cells =
    row === null ? base.rows.flatMap((r) => r.cells) : (base.rows[Number(row[1]) - 1]?.cells ?? []);
  return cells.flatMap((c) =>
    c.anchor === null || (row === null ? `{${c.anchor}}` !== key : named.has(`{${c.anchor}}`))
      ? []
      : [{ anchor: c.anchor, expect: wordsOf(c.text) }],
  );
}

/** A cell's words a target's expect names: its first paragraph's (` ¶ ` parts them on its line), to a line break. */
const wordsOf = (text: string): string =>
  plainOf((text.split(" ¶ ")[0] ?? "").split("↵")[0] ?? "");

interface CellRef {
  readonly anchor: string;
  readonly expect: string;
}

/** The entries the line dropped, less a cell whose row the line now names whole. */
function goneOf(
  base: PieceNode,
  had: ReadonlyMap<string, string>,
  is: ReadonlyMap<string, string>,
): string[] {
  const rowOf = (key: string): string =>
    `row ${base.rows.findIndex((r) => r.cells.some((c) => `{${c.anchor ?? ""}}` === key)) + 1}`;
  return [...had.keys()].filter((k) => !is.has(k) && !(k.startsWith("{") && is.has(rowOf(k))));
}

/** The colour an entry sends: its first word as a colour, or null for a fill's `none`; undefined when it is neither. */
function sent(key: "fill" | "color", value: string): string | null | undefined {
  const first = value.split(" ")[0] ?? "";
  if (key === "fill" && first === "none") return null;
  return colourOf(first) ?? undefined;
}

/** One kind's changed entries as deck.style ops on the cells they name. */
function kindChanges(
  at: At,
  t: Target,
  sides: { readonly base: PieceNode; readonly now: PieceNode },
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
  const gone = goneOf(sides.base, had, is);
  if (gone.length > 0)
    problems.push({
      at,
      why: `a save sets a cell's colour and takes none away, so ${gone.join(", ")} stays: write the colour it should have`,
    });
  const named = new Set([...is.keys()].filter((k) => k.startsWith("{")));
  // A cell no longer named on its own takes its row's colour, which an unchanged row entry sends to it alone.
  const unnamed = new Set([...had.keys()].filter((k) => k.startsWith("{") && !is.has(k)));
  return [...is].flatMap(([key, value]) => {
    const all = cellsOf(sides.base, key, named);
    const same = had.get(key) === value;
    const cells = same ? all.filter((c) => unnamed.has(`{${c.anchor}}`)) : all;
    if (cells.length === 0) {
      if (!same) problems.push({ at, why: `${key} is no cell of {${t.anchor}}` });
      return [];
    }
    const colour = sent(kind.key, value);
    if (colour === undefined) {
      problems.push({
        at,
        why: `${q(value)} is no colour: write six hex digits, or a theme colour such as accent1`,
      });
      return [];
    }
    const op = { set: { [kind.key]: colour }, targets: cells, departure: true };
    const what = `{${t.anchor}} ${key} ${kind.words} ${colour ?? "none"}`;
    return [
      change(
        at,
        what,
        "deck.style",
        op,
        cells.map((c) => c.anchor),
        t.slide,
      ),
    ];
  });
}

/** The changes of a table line's cell colours. */
export function cellColourChanges(
  at: At,
  t: Target,
  sides: { readonly base: PieceNode; readonly now: PieceNode },
  problems: Problem[],
): Change[] {
  if (sides.base.rows.length === 0) return [];
  return KINDS.flatMap((k) => kindChanges(at, t, sides, k, problems));
}
