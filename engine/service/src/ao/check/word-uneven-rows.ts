// Rows of a Word table that count more columns than the table has, or fewer, since a script copied a cell that spans two
// columns into a place of one, or took a cell out: each cell after it belongs to another column than the one it stands
// under, so that merged cells do not meet, and python-docx cannot read the row.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, cellWidth, child, gridWidths, type Named, type WRow } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import { wordRead } from "./word-read.ts";
import { allWords } from "./word-tokens.ts";

interface Uneven {
  readonly row: WRow;
  readonly counts: number;
  readonly words: readonly string[];
  /** The place, from 1, of its one cell that spans several columns and asks for the width of one; null for none, or several. */
  readonly over: number | null;
}
interface Table {
  readonly name: string;
  /** The words over it. */
  readonly over: string;
  readonly columns: number;
  readonly rows: number;
  readonly uneven: readonly Uneven[];
  /** Whether its rows count the same columns, though the list of its widths has another number: Word goes by the rows. */
  readonly even: boolean;
}

function outside(n: Named, row: WRow): number {
  const pr = child(n, row.at, "w:trPr");
  return pr < 0 ? 0 : ["w:gridBefore", "w:gridAfter"].reduce((sum, name) => { const c = child(n, pr, name); return sum + (c < 0 ? 0 : Number(attr(n, c, "w", "val") ?? 0)); }, 0);
}
/** Two widths this near one another, in twentieths of a point, are one. */
const NEAR = 20;

function tablesIn(doc: OpenDocument): Table[] {
  const { view, paras } = wordRead(doc);
  const body = view.wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return [];
  const n = body.named;
  return body.blocks.flatMap((t): Table[] => {
    if (t.k !== "tbl") return [];
    const grid = gridWidths(n, t.at);
    const rows = t.rows.map((row) => ({ row, counts: outside(n, row) + row.cells.reduce((sum, c) => sum + c.span, 0) }));
    const wide = (row: WRow): number[] => {
      let at = outside(n, row);
      return row.cells.flatMap((c, k) => {
        const [first, own] = [grid[at] ?? 0, cellWidth(n, c.at)];
        at += c.span;
        return c.span > 1 && own?.unit === "dxa" && Math.abs(own.value - first) <= NEAR ? [k + 1] : [];
      });
    };
    const uneven = rows.filter((r) => r.counts !== grid.length).map(({ row, counts }): Uneven => {
      const over = wide(row);
      return { row, counts, words: row.cells.map((c) => allWords(n, c.at)), over: over.length === 1 ? (over[0] ?? null) : null };
    });
    const name = rows.map(({ row }) => row.cells.map((c) => allWords(n, c.at)).filter((w) => w !== "").join(" | ")).find((w) => w !== "") ?? "";
    const over = paras.findLast((p) => p.para.at < t.at && !p.cell && p.said !== "")?.said ?? "";
    return grid.length === 0 ? [] : [{ name, over, columns: grid.length, rows: rows.length, uneven, even: rows.length > 1 && new Set(rows.map((r) => r.counts)).size === 1 }];
  });
}

const nth = (k: number): string => `${k}${["th", "st", "nd", "rd"][k % 100 > 10 && k % 100 < 14 ? 0 : k % 10] ?? "th"}`;

/** Whether rows of its tables count more columns than these have: what is reckoned of a cell by its column is not so then. */
export const isUneven = (doc: OpenDocument): boolean => tablesIn(doc).some((t) => t.uneven.some((r) => r.counts > t.columns));

export function unevenRows(was: OpenDocument | null, now: OpenDocument): Finding[] {
  const all = tablesIn(now);
  const uneven = all.filter((t) => t.uneven.length > 0 && !t.even);
  if (uneven.length === 0) return [];
  const old = was === null ? [] : tablesIn(was);
  return uneven.flatMap((t): Finding[] => {
    const same = old.find((o) => o.name === t.name);
    if (same !== undefined && same.uneven.length > 0) return [];
    const more = t.uneven.filter((r) => r.counts > t.columns);
    const rows = more.length > 0 ? more : same === undefined ? [] : t.uneven;
    const [first] = rows;
    if (first === undefined) return [];
    const one = rows.length === 1;
    const start = `"${cut(first.words.filter((w) => w !== "").join(" | "), 40)}"`;
    const isOne = rows.every((r) => r.counts === first.counts);
    const over = rows.every((r) => r.over !== null) ? first.over : null;
    const counts = `${one ? "counts" : "count"} ${isOne ? first.counts : first.counts > t.columns ? "more" : "fewer"} ${isOne && first.counts === 1 ? "column" : "columns"} where the table has ${t.columns}`;
    const cause = over === null ? "" : `: a cell in ${one ? "it" : "each"} spans several columns and is as wide as one`;
    return [
      {
        key: `uneven rows ${t.name} ${first.words.join(" ")}`,
        at: `${t.name === "" ? "a table" : `the table "${cut(t.name, 48)}"`}${t.over !== "" && all.filter((x) => x.name === t.name).length > 1 ? ` under "${cut(t.over, 40)}"` : ""}`,
        seen: `${one ? `its row ${start}` : `${rows.length} of its rows, from ${start} on,`} ${counts}${cause}, so the cells after it belong to other columns than they stand under`,
        fix: over === null ? `Give ${one ? "the row" : "each"} cells for ${t.columns} columns, each counted as often as its w:gridSpan says` : `Take the w:gridSpan off that cell${one ? `, the row's ${nth(over)}` : ` in each (the ${nth(over)} in the first of them)`}`,
        rank: 1,
      },
    ];
  });
}
