// A merged cell of a Word table that stands as several now, each with its words: a script that reads a table cell by
// cell meets a merged one once for every column and row it covers, and writes its words as often.
import type { WBlock, WCell, WTable } from "../../core/index.ts";
import { cut, some, type Finding } from "./things.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";

export const tablesOf = (blocks: readonly WBlock[]): WTable[] =>
  blocks.flatMap((b) => (b.k === "tbl" ? [b] : b.k === "sdt" ? tablesOf(b.blocks) : []));

/** A cell, and the rows of its table from its own on, for what stands beside and under it. */
interface Placed {
  readonly cell: WCell;
  readonly rows: WTable["rows"];
  readonly column: number;
}
const firstPara = (c: WCell): number => c.blocks.find((b) => b.k === "p")?.at ?? -1;

function cellsOf(read: WordRead): Map<number, Placed> {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body");
  return new Map(
    tablesOf(body?.blocks ?? []).flatMap((t) =>
      t.rows.flatMap((r, k) => r.cells.map((cell, column) => [firstPara(cell), { cell, column, rows: t.rows.slice(k) }] as const)),
    ),
  );
}
const isMerged = ({ cell }: Placed): boolean => cell.span > 1 || cell.vmerge === "restart";

/** How often the words of a cell stand side by side, or one under another. */
function times(read: WordRead, { rows, column }: Placed, words: string): number {
  const says = (c: WCell | undefined): boolean => c !== undefined && read.at.get(firstPara(c))?.words === words;
  const run = (cells: readonly (WCell | undefined)[]): number => {
    const end = cells.findIndex((c) => !says(c));
    return end < 0 ? cells.length : end;
  };
  return Math.max(run(rows[0]?.cells.slice(column) ?? []), run(rows.map((r) => r.cells[column])));
}

export function apartFindings(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  const [olds, news] = [cellsOf(was), cellsOf(now)];
  const apart = [...olds].flatMap(([at, old]): { p: TextPara; n: number }[] => {
    const p = was.at.get(at);
    const to = p === undefined ? undefined : pairs.to.get(p);
    const cell = to === undefined ? undefined : news.get(to.para.at);
    if (p === undefined || to === undefined || cell === undefined || !isMerged(old) || isMerged(cell)) return [];
    const n = times(now, cell, to.words);
    return n > 1 ? [{ p: to, n }] : [];
  });
  if (apart.length === 0) return [];
  return [
    {
      ...{ key: `cells apart ${apart.map((a) => a.p.words.slice(0, 40)).join("|")}`, at: "the text", rank: 1 },
      seen: `${apart.length === 1 ? "a merged cell stands" : `${apart.length} merged cells stand`} as several now, each with the words of the one: ${some(apart.map((a) => `"${cut(a.p.said, 40)}" ${a.n} times`))}`,
      fix: "Merge them, and write the words once",
    },
  ];
}
