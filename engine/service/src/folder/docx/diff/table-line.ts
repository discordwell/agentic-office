// A new table's own ⟦table⟧ line, written with no anchor directly above its new rows: its look is the new table's, set
// in the save that makes it, in the words an old table's line shows (parse/table-words.ts): a table style's name, widths
// in points, fixed columns, header row or no header row, and kept on one page, which a new table that fits one is
// already; no lines; rows 143.5 mm, the height of every row whose own line gives none; gutter 24 pt, the room between
// its columns' words; cells 6 pt before and cells 6 pt after, every cell paragraph's space before and after, and cells
// keep with next, every row kept with the next and the last with the line after; width 100% or width 450 pt, its whole
// width; its cells' face, as Cambria 10 pt or colour 1F3864; and rows not split and last rows kept, which every new
// table has. A count the line carries, as ⟦table · 2 columns⟧, and merged cells, which its rows show, are the save's to
// write. Any other word is refused, named, with the words it takes and the line less that word, a fill with where a cell's fill goes,
// and a ⟦table⟧ line with no new rows under it with where its rows go.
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
  fillGoes,
  isCellsWord,
  isTableLook,
  shadeOf,
  TABLE_LOOK,
  TABLE_TAKES,
} from "../parse/table-words.ts";
import { isNewTableLine } from "./apart.ts";
import type { Collect } from "./collect.ts";
import { faceChange } from "./face-change.ts";
import { metaFace } from "./faces.ts";
import { lineText } from "./line.ts";
import { problem, tableShape } from "./problems.ts";
import type { Entry } from "./seq.ts";

/** What a table's line shows of its rows, as "2 columns", "3 rows", "3 rows × 2 columns" or "merged cells". */
const COUNT = /^(?:\d+ (?:rows? × \d+ columns?|rows?|columns?)|merged cells)$/u;
const { noLines: NO_LINES, fixed: FIXED, header: HEADER, noHeader: NO_HEADER, kept: KEPT } =
  TABLE_LOOK;
const SPACE = /^cells (\d+(?:\.\d+)?) pt (before|after)$/u;
const TAKES = `a table style's name, as [Table Grid], its words' look, as Cambria 10 pt · colour 1F3864, and ${TABLE_TAKES.join(" · ")} · width 100%, joined by " · "`;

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
  const shaded = words.filter((w) => shadeOf(w) !== null);
  if (shaded.length > 0 && first?.kind === "row") {
    const fills = first.cells.map(() => shadeOf(shaded[0] ?? ""));
    const kept = words.filter((w) => !shaded.includes(w));
    return refuse(
      `[${shaded.join(" · ")}] is not a word a table's line takes: ${fillGoes(lineText({ ...first, anchor: "new", fills }))}, its line ${first.at.line} for the first row.`,
      `${kept.length === 0 ? "" : `[${kept.join(" · ")}] `}⟦table⟧`,
    );
  }
  const width = words.map(tableWidthOf).find((x) => x !== null) ?? null;
  const face = faceChange(undefined, metaFace(words));
  const named = words.filter(
    (w) => !isTableLook(w) && !isFaceWord(w) && tableWidthOf(w) === null && !untaken(w),
  );
  const widths = words.map(widthsOf).find((x) => x !== null) ?? null;
  const odd = [...words.filter(untaken), ...(named.length > 1 ? named : [])];
  if (odd.length > 0 || (widths !== null && widths.length !== columns)) {
    const fits = widths === null || widths.length === columns;
    const kept = words.filter((w) => !odd.includes(w) && (fits || widthsOf(w) === null));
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
    ...(words.length === 0
      ? {}
      : {
          lined: {
            words,
            ...(widths === null ? {} : { widths }),
            ...(width === null ? {} : { width }),
            ...(face === null ? {} : { face }),
            ...(words.includes(FIXED) ? { fixed: true as const } : {}),
            ...(words.includes(NO_LINES) ? { lines: false as const } : {}),
            ...(gutter === null ? {} : { gutter }),
            ...(header === undefined ? {} : { header }),
          },
        }),
  };
}
