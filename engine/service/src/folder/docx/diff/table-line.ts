// A new table's own ⟦table⟧ line, written with no anchor directly above its new rows: its look is the new table's, set
// in the save that makes it, in the words an old table's line shows: a table style's name, widths in points, fixed
// columns, header row or no header row, and kept on one page, which a new table that fits one is already; no lines;
// rows 143.5 mm, the height of every row whose own line gives none; and gutter 24 pt, the room between its columns'
// words. A count the line carries, as ⟦table · 2 columns⟧, is the save's to write. Any other word is refused with the
// words it takes, and a ⟦table⟧ line with no new rows under it with where its rows go.
import type { NewBlock } from "@agentic-office/types";
import { gutterOf, heightOf, isFaceWord, widthsOf } from "@agentic-office/contracts/marks";
import { isTableLook, TABLE_LOOKS, TABLE_TAKES } from "../parse/table-words.ts";
import { isNewTableLine } from "./apart.ts";
import type { Collect } from "./collect.ts";
import { problem, tableShape } from "./problems.ts";
import type { Entry } from "./seq.ts";

/** A count a table's line shows, as "2 columns", "3 rows" or "3 rows × 2 columns". */
const COUNT = /^\d+ (?:rows? × \d+ columns?|rows?|columns?)$/u;
const [FIXED, NO_LINES, HEADER, NO_HEADER, KEPT] = TABLE_LOOKS;
const TAKES = `a table style's name, as [Table Grid], and ${TABLE_TAKES.join(" · ")}, joined by " · "`;

type Fields = Pick<NewBlock, "tableStyle" | "lined" | "kept" | "heights">;

/** The line's words: those of its [ ] and those after its count in ⟦ ⟧. */
function wordsOf(e: Entry): string[] {
  const line = e.line.kind === "fixed" ? e.line : null;
  const inner = (line?.raw ?? "").slice(1, -1).split(" · ").slice(1);
  return [...(line?.meta ?? []), ...inner]
    .map((w) => w.trim())
    .filter((w) => w !== "" && !COUNT.test(w));
}

/** The new table's fields its line asks for: {} with no line of its own; null when the line is refused, its problem told. */
export function newTableLine(
  head: Entry | undefined,
  rows: readonly Entry[],
  out: Collect,
): Fields | null {
  if (head === undefined || !isNewTableLine(head)) return {};
  const first = rows[0]?.line;
  const columns = first?.kind === "row" ? first.cells.length : 0;
  const wrote = head.line.kind === "fixed" ? head.line.raw : "";
  const refuse = (said: string, instead: string | null): null => {
    out.problems.push(problem(tableShape(said), head.line.at, wrote, instead));
    return null;
  };
  if (rows.length === 0)
    return refuse(
      `${wrote} is a new table's line: write its rows under it, as | cell | cell |, or take it out. An old table's look goes on its own {anchor} ⟦table⟧ line.`,
      null,
    );
  const words = wordsOf(head);
  const named = words.filter((w) => !isTableLook(w));
  const widths = words.map(widthsOf).find((x) => x !== null) ?? null;
  const odd = named.length > 1 ? named : named.filter(isFaceWord);
  if (odd.length > 0 || (widths !== null && widths.length !== columns)) {
    const kept = words.filter((w) => !odd.includes(w) && widthsOf(w) === null);
    const instead = `${kept.length === 0 ? "" : `[${kept.join(" · ")}] `}⟦table⟧`;
    const what =
      odd.length > 0
        ? `[${odd.join(" · ")}] is not a word a table's line takes`
        : `[widths …] names ${widths?.length} widths for ${columns} columns`;
    return refuse(`${what}: a new table's line takes ${TAKES}.`, instead);
  }
  const header = words.includes(NO_HEADER) ? false : words.includes(HEADER) ? true : undefined;
  const gutter = words.map(gutterOf).find((g) => g !== null) ?? null;
  const style = named[0];
  // Every row takes the line's [rows …] height, but a row whose own line writes one.
  const all = words.map((w) => heightOf(w, "rows")).find((h) => h !== null) ?? null;
  const heights = rows.map((e) => (e.line.kind === "row" ? e.line.height : undefined) ?? all);
  return {
    ...(style === undefined ? {} : { tableStyle: style }),
    ...(all === null ? {} : { heights }),
    ...(words.includes(KEPT) ? { kept: true as const } : {}),
    ...(words.length === 0
      ? {}
      : {
          lined: {
            words,
            ...(widths === null ? {} : { widths }),
            ...(words.includes(FIXED) ? { fixed: true as const } : {}),
            ...(words.includes(NO_LINES) ? { lines: false as const } : {}),
            ...(gutter === null ? {} : { gutter }),
            ...(header === undefined ? {} : { header }),
          },
        }),
  };
}
