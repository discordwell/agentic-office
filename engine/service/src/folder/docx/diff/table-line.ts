// A new table's own ⟦table⟧ line, written with no anchor directly above its new rows: its look is the new table's, set
// in the save that makes it, in the words an old table's line shows (parse/table-words.ts): a table style's name, widths
// in points, fixed columns, header row or no header row, and kept on one page, which a new table that fits one is
// already; no lines; rows 143.5 mm, the height of every row whose own line gives none; gutter 24 pt, the room between
// its columns' words; cells 6 pt before and cells 6 pt after, every cell paragraph's space before and after, and cells
// keep with next, every row kept with the next and the last with the line after; width 100% or width 450 pt, its whole
// width; its cells' face, as Cambria 10 pt or colour 1F3864; and rows not split and last rows kept, which every new
// table has. A word like one of these is read as it (tableWord), and header row shaded D9E2F3 fills the first row's cells
// that write no fill. A count the line carries, as ⟦table · 2 columns⟧, and merged cells, which its rows show, are the
// save's to write. A word it does not take is left out of the look, and the receipt's note on the table names it and
// says why; the table and the other words are written. A ⟦table⟧ line with no new rows under it is refused with where
// its rows go.
import type { NewBlock } from "@agentic-office/types";
import {
  gutterOf,
  heightOf,
  isFaceWord,
  tableWidthOf,
  widthsOf,
} from "@agentic-office/contracts/marks";
import {
  ALL,
  CELLS,
  headShadeOf,
  isCellsWord,
  isTableLook,
  LINES,
  shadeOf,
  TABLE_LOOK,
  tableWord,
} from "../parse/table-words.ts";
import { isNewTableLine } from "./apart.ts";
import type { BaseEntry } from "./base.ts";
import type { Collect } from "./collect.ts";
import { faceChange } from "./face-change.ts";
import { metaFace } from "./faces.ts";
import { problem, tableShape } from "./problems.ts";
import type { Entry } from "./seq.ts";

/** What a table's line shows of its rows, as "2 columns", "3 rows", "3 rows × 2 columns" or "merged cells". */
const COUNT = /^(?:\d+ (?:rows? × \d+ columns?|rows?|columns?)|merged cells)$/u;
const { noLines: NO_LINES, fixed: FIXED, header: HEADER, noHeader: NO_HEADER, kept: KEPT } =
  TABLE_LOOK;
const SPACE = /^cells (\d+(?:\.\d+)?) pt (before|after)$/u;

/** A whole width no table has: none, one past the text width, or one wider than Word's widest page. */
const noWidth = (w: ReturnType<typeof tableWidthOf>): boolean =>
  w !== null && ("percent" in w ? w.percent <= 0 || w.percent > 100 : w.points <= 0 || w.points > 1584);

/** A word a new table's line does not take: a cells word but its space or keep, or a whole width no table has. */
const untaken = (w: string): boolean =>
  noWidth(tableWidthOf(w)) ||
  (isCellsWord(w) && w !== ALL && !SPACE.test(w)) ||
  (w.startsWith(CELLS) && !isCellsWord(w));

type Fields = Pick<
  NewBlock,
  "tableStyle" | "lined" | "kept" | "withNext" | "heights" | "cellSpaceBefore" | "cellSpaceAfter"
>;

/** The line's words: those of its [ ] and those after its count in ⟦ ⟧. */
function wordsOf(e: Entry): string[] {
  const line = e.line.kind === "fixed" ? e.line : null;
  const inner = (line?.raw ?? "").slice(1, -1).split(" · ").slice(1);
  return [...(line?.meta ?? []), ...inner]
    .map((w) => w.trim())
    .filter((w) => w !== "" && !COUNT.test(w))
    .map(tableWord);
}

/** Why a word of the line is left out of the look; null for one it takes. */
function leftOut(w: string, columns: number): string | null {
  const widths = widthsOf(w);
  if (widths !== null && widths.length !== columns)
    return `${widths.length} ${widths.length === 1 ? "width" : "widths"} for ${columns} columns`;
  const shade = shadeOf(w);
  if (shade !== null) return `a cell's fill goes in its own [ ], as | [shaded ${shade}] words |`;
  return untaken(w) ? NOT_TAKEN : null;
}
const NOT_TAKEN = "no word of a table's look";

/** A table style's name among the words that are no look: the first written as a name is, else the first. */
const styleIn = (named: readonly string[]): string | undefined =>
  named.find((w) => /^\p{Lu}/u.test(w)) ?? named[0];

/**
 * What a new table of rows that left table `from` takes of it where its own line asks for no other: its columns'
 * widths, and no header row where its first row was none there.
 */
export function asLeft(
  first: Entry | undefined,
  from: BaseEntry | null,
  lined: NewBlock["lined"],
): Pick<NewBlock, "lined"> {
  if (from?.line.kind !== "fixed" || first?.line.kind !== "row") return {};
  const widths = (from.line.meta ?? []).map(widthsOf).find((x) => x !== null) ?? null;
  const same = widths?.length === first.line.cells.length && lined?.widths === undefined && lined?.width === undefined;
  const body = first.from?.block.kind === "row" && !first.from.block.header && lined?.header === undefined;
  if (!same && !body) return {};
  const more = { ...(same ? { widths } : {}), ...(body ? { header: false } : {}) };
  return { lined: { ...(lined ?? { words: [] }), ...more } };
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
  if (rows.length === 0) {
    const typed = head.line.kind === "fixed" ? head.line.raw : "";
    const said = `${typed} is a new table's line: write its rows under it, as | cell | cell |, or take it out. An old table's look goes on its own {anchor} ⟦table⟧ line.`;
    out.problems.push(problem(tableShape(said), head.line.at, typed, null));
    return null;
  }
  const wrote = wordsOf(head);
  const heading = wrote.map(headShadeOf).find((f) => f !== null) ?? null;
  if (heading !== null && first?.kind === "row" && rows[0] !== undefined)
    rows[0].line = { ...first, fills: first.cells.map((_, k) => first.fills?.[k] ?? heading) };
  const asked = wrote.filter((w) => headShadeOf(w) === null);
  const taken = asked.filter((w) => leftOut(w, columns) === null);
  const named = taken.filter((w) => !isTableLook(w) && !isFaceWord(w) && tableWidthOf(w) === null);
  const style = styleIn(named);
  const words = taken.filter((w) => w === style || !named.includes(w));
  const left = asked
    .filter((w) => !words.includes(w))
    .map((w) => `"${w}" (${leftOut(w, columns) ?? NOT_TAKEN})`);
  const width = words.map(tableWidthOf).find((x) => x !== null) ?? null;
  const face = faceChange(undefined, metaFace(words));
  const widths = words.map(widthsOf).find((x) => x !== null) ?? null;
  const header = words.includes(NO_HEADER) ? false : words.includes(HEADER) ? true : undefined;
  const gutter = words.map(gutterOf).find((g) => g !== null) ?? null;
  // Every row takes the line's [rows …] height, but a row whose own line writes one.
  const all = words.map((w) => heightOf(w, "rows")).find((h) => h !== null) ?? null;
  const heights = rows.map((e) => (e.line.kind === "row" ? e.line.height : undefined) ?? all);
  const space = (side: "before" | "after"): string | undefined =>
    words.map((w) => SPACE.exec(w)).filter((m) => m?.[2] === side).at(-1)?.[1];
  const [before, after] = [space("before"), space("after")];
  return {
    ...(style === undefined ? {} : { tableStyle: style }),
    ...(all === null ? {} : { heights }),
    ...(words.includes(KEPT) || words.includes(ALL) ? { kept: true as const } : {}),
    ...(words.includes(ALL) ? { withNext: true as const } : {}),
    ...(before === undefined ? {} : { cellSpaceBefore: Number(before) }),
    ...(after === undefined ? {} : { cellSpaceAfter: Number(after) }),
    ...(words.length === 0 && left.length === 0
      ? {}
      : {
          lined: {
            words,
            ...(widths === null ? {} : { widths }),
            ...(width === null ? {} : { width }),
            ...(face === null ? {} : { face }),
            ...(words.includes(FIXED) ? { fixed: true as const } : {}),
            ...(words.includes(NO_LINES) ? { lines: false } : words.includes(LINES) ? { lines: true } : {}),
            ...(gutter === null ? {} : { gutter }),
            ...(header === undefined ? {} : { header }),
            ...(left.length === 0 ? {} : { left }),
          },
        }),
  };
}
