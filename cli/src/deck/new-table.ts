// A new table's facts on its line, a new slide's placeholder table's among them: what its add takes, its widths, text
// size and header mark, and its cells' colours, `cell fills row 2 accent2` and `cell text row 2 FFFFFF`, each a
// follow-up op on the cells, which it names by their place until the add has made them (made-names.ts).
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { WIDTHS } from "./departs.ts";
import { cellsSaid, colourSent, KINDS, wordsOf } from "./diff-cells.ts";
import { isMeasured, kindOf } from "./facts.ts";
import { newTableLines } from "./diff-table-lines.ts";
import { cellToken, type NewPieceAt } from "./new-piece.ts";
import { strayWords } from "./stray.ts";
import { entriesOf, isNamed } from "./table-entries.ts";
import { noSize, TEXT_SIZE } from "./text-size.ts";

/** The kinds of fact (facts.ts) a new table is given. */
const TAKEN: ReadonlySet<string> = new Set(["widths", "size", "lines", "cell fills", "cell text", "header"]);

/** A table's style on a new table's line, as a copied line carries it: a new table takes the deck's table look. */
export const STYLE: RegExp = /^(?:table style |no table style$)/u;

/** What a new table's add takes of its line's facts. */
export interface TableFacts {
  readonly header?: false;
  readonly widths?: readonly number[];
  readonly size?: number;
}

/**
 * A new table's `widths … in`, `text N pt` and `no header row marked` as deck.table's add takes them, {} with none;
 * null for widths that are not one a column, a fact that is no size or one a new table does not take, or words after its
 * colon, named.
 */
export function tableFacts(at: At, p: PieceNode, problems: Problem[]): TableFacts | null {
  const refuse = (why: string): null => {
    problems.push({ at, why });
    return null;
  };
  const words = strayWords(p, "table");
  if (words !== null) return refuse(words);
  const columns = p.rows[0]?.cells.length ?? 0;
  const said = p.facts.find((f) => f.startsWith("widths "));
  const widths = said === undefined ? undefined : WIDTHS.exec(said)?.[1]?.split(", ").map(Number);
  if (said !== undefined && widths?.length !== columns)
    return refuse(
      `${q(said)} is not ${columns} widths: write one width in inches a column, as \`widths 2.00, 3.50 in\``,
    );
  const fact = p.facts.find((f) => /^text \d/u.test(f));
  const pt = fact === undefined ? undefined : TEXT_SIZE.exec(fact)?.[1];
  if (fact !== undefined && pt === undefined) return refuse(noSize(fact, "text 14 pt"));
  const other = p.facts.find((f) => !TAKEN.has(kindOf(f) ?? "") && !isMeasured(f) && !STYLE.test(f));
  if (other !== undefined)
    return refuse(
      `${q(other)} is no fact a new table's line takes: it takes \`widths 2.00, 3.50 in\`, \`text N pt\`, \`lines 1 pt RRGGBB\`, \`no header row marked\` and its cells' colours, \`cell fills row 2 accent1\` and \`cell text row 2 RRGGBB\``,
    );
  return {
    ...(p.facts.some((f) => kindOf(f) === "header") ? { header: false } : {}),
    ...(widths === undefined ? {} : { widths }),
    ...(pt === undefined ? {} : { size: Number(pt) }),
  };
}

/** A new table's cell by its place, with the words an op expects there, and its anchor where its line was copied. */
interface Cell {
  readonly row: number;
  readonly token: string;
  readonly anchor: string | null;
  readonly expect: string;
}

const cellsOf = (key: string, p: PieceNode): Cell[] =>
  p.rows.flatMap((r, i) =>
    r.cells.map((c, k) => ({
      row: i + 1,
      token: cellToken(key, i, k),
      anchor: c.anchor === null ? null : `{${c.anchor}}`,
      expect: wordsOf(c.text),
    })),
  );

/**
 * The lines and colours a new table's line gives its cells, the colours by row or by an anchor the line was copied
 * with, each set once the table is made, `of` the table's name; null, with nothing made, for an entry that names no
 * cell, colour or line, named.
 */
export function tableColours(at: NewPieceAt, line: At, p: PieceNode, problems: Problem[], of = "its"): Change[] | null {
  const cells = cellsOf(at.key, p);
  const out: Change[] = [];
  const refuse = (why: string): null => {
    problems.push({ at: line, why });
    return null;
  };
  for (const kind of KINDS) {
    const entries = entriesOf(p, kind.fact);
    if ("bad" in entries)
      return refuse(`${q(entries.bad)} names no cell: write \`row 2 accent1\` after \`${kind.fact.trim()}\``);
    const others = new Set(entries.keys());
    for (const [name, value] of entries) {
      const row = /^row (\d+)$/u.exec(name);
      const named = cells.filter((c) =>
        name === "all"
          ? !isNamed(others, c.row, c.anchor)
          : row === null
            ? c.anchor === name
            : c.row === Number(row[1]) && !(c.anchor !== null && entries.has(c.anchor)),
      );
      if (named.length === 0)
        return refuse(`${name} is no cell of this new table, which has ${p.rows.length} rows: name a row, as \`row 2 accent1\``);
      const colour = colourSent(kind.key, value);
      if (colour === undefined)
        return refuse(`${q(value)} is no colour: write six hex digits, or a theme colour such as accent1`);
      const tokens = named.map((c) => c.token);
      out.push(
        change(
          { file: at.file, line: at.line },
          `${name === "all" && of === "its" ? "" : `${of} `}${cellsSaid(name, kind, colour)}`,
          "deck.style",
          {
            set: { [kind.key]: colour },
            targets: named.map((c) => ({ anchor: c.token, expect: c.expect })),
            departure: true,
          },
          tokens,
          at.slide,
          at.key,
        ),
      );
    }
  }
  const lines = newTableLines(at, line, p, problems, of);
  return lines === null ? null : [...lines, ...out];
}
