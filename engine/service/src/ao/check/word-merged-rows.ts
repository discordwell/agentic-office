// Rows of a Word table that belong to another merged cell since a change: a script that takes out the row in which a
// merged cell begins leaves the rest of it, and Word lets a cell that goes on (w:vMerge) go on with whatever cell stands
// above it. "Stakes", which stood under "Winter", then stands under "Autumn".
import type { WCell, WTable } from "../../core/index.ts";
import { tablesOf } from "./word-cells-apart.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";
import { cut, some, type Finding } from "./things.ts";

interface Row {
  readonly table: WTable;
  readonly row: number;
}
const paras = (c: WCell): number[] => c.blocks.flatMap((b) => (b.k === "p" ? [b.at] : []));

/** The cell of a row that begins at a column of the grid. */
function cellAt(t: WTable, row: number, col: number): WCell | undefined {
  let from = 0;
  for (const c of t.rows[row]?.cells ?? []) {
    if (from === col) return c;
    from += c.span;
  }
  return undefined;
}
/** The cell with which one that goes on begins, and its row; null where no cell above it does. */
function beginning(t: WTable, row: number, col: number): { readonly cell: WCell; readonly row: number } | null {
  for (let r = row - 1; r >= 0; r--) {
    const c = cellAt(t, r, col);
    if (c?.vmerge === "restart") return { cell: c, row: r };
    if (c?.vmerge !== "continue") return null;
  }
  return null;
}

interface Strayed {
  /** The words of the row beside the merged cell. */
  readonly row: string;
  readonly was: string;
  /** The words it stands under now; null for none, where its cell shows nothing. */
  readonly now: string | null;
}

export function rowsStrayed(was: WordRead, now: WordRead, pairs: ParaPairs): Strayed[] {
  const bodyOf = (read: WordRead): WTable[] => tablesOf(read.view.wdoc.stories.find((s) => s.scope === "body")?.blocks ?? []);
  const rowOf = new Map<number, Row>(bodyOf(now).flatMap((table) => table.rows.flatMap((r, row) => r.cells.flatMap(paras).map((at) => [at, { table, row }] as const))));
  const wordsOf = (read: WordRead, c: WCell): TextPara[] => paras(c).flatMap((at) => { const p = read.at.get(at); return p === undefined || p.words.trim() === "" ? [] : [p]; });
  return bodyOf(was).flatMap((t) =>
    t.rows.flatMap((r, row): Strayed[] => {
      let col = 0;
      const all = r.cells.map((cell) => { const at = col; col += cell.span; return { cell, at }; });
      return all.filter(({ cell }) => cell.vmerge === "continue").flatMap(({ at }): Strayed[] => {
        const from = beginning(t, row, at);
        const [head] = from === null ? [] : wordsOf(was, from.cell);
        // The row as it is now, by the first of its other words that still stands.
        const beside = all.filter(({ cell }) => cell.vmerge !== "continue").flatMap(({ cell }) => wordsOf(was, cell));
        const to = beside.map((p) => pairs.to.get(p)).find((p) => p !== undefined);
        const is = to === undefined ? undefined : rowOf.get(to.para.at);
        if (from === null || head === undefined || is === undefined || pairs.to.get(head) !== undefined) return [];
        // A row that still stands had its cell rewritten, as a timetable's hour whose club makes room for another.
        const first = (t.rows[from.row]?.cells ?? []).filter((c) => c !== from.cell).flatMap((c) => wordsOf(was, c));
        if (first.length === 0 || first.some((p) => pairs.to.get(p) !== undefined)) return [];
        if (cellAt(is.table, is.row, at)?.vmerge !== "continue") return [];
        const under = beginning(is.table, is.row, at);
        const words = under === null ? [] : wordsOf(now, under.cell);
        if (words[0]?.words === head.words) return [];
        return [{ row: beside.map((p) => p.said).join(" | "), was: head.said, now: words[0]?.said ?? null }];
      });
    }),
  );
}

export function strayedFindings(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  return [...Map.groupBy(rowsStrayed(was, now, pairs), (s) => `${s.was}|${s.now ?? ""}`).values()].flatMap((all): Finding[] => {
    const [first] = all;
    if (first === undefined) return [];
    const one = all.length === 1;
    const rows = some(all.map((s) => `"${cut(s.row, 40)}"`));
    const [had, has] = [`"${cut(first.was, 40)}"`, first.now === null ? null : `"${cut(first.now, 40)}"`];
    return [
      {
        ...{ key: `rows strayed ${first.was} ${all.map((s) => s.row).join("|")}`, at: "the text", rank: 1 as const },
        seen: `${one ? "the row" : "the rows"} ${rows} of a table ${one ? "stands" : "stand"} ${has === null ? `beside an empty cell, where ${had} stood` : `under ${has} now, and stood under ${had}`}: the merged cell began in a row that is gone, and what was left of it goes on with the cell above`,
        fix: `Let ${one ? "that row's cell" : "the first of these rows"} begin the merged cell (<w:vMerge w:val="restart"/>), and write ${had} in it`,
      },
    ];
  });
}
