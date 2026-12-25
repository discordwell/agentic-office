// The last entry of a list that a change wrote the next one over, as a script does that counts a sheet's rows by one too
// few: v8 and then v10, and nowhere what v9 said. For the lists of a workbook and the tables of a Word file: a numbered
// one whichever end of it the newest entry stands at, another one where two new rows or more begin in the last one's place.
import type { WTable } from "../../core/index.ts";
import { isFilled, regionsOf, shownText } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { rowsNow } from "./book-rows.ts";
import { sheetsNow } from "./book-things.ts";
import { cut, type Finding } from "./things.ts";
import { tablesOf } from "./word-cells-apart.ts";
import type { WordRead } from "./word-read.ts";

/** The number of an entry: "v9", "0.4", "R-204". */
interface Count {
  readonly before: string;
  readonly parts: readonly number[];
}
function countOf(text: string): Count | null {
  const [, before = "", digits = ""] = /^(\D{0,16}?)(\d{1,9}(?:\.\d{1,4}){0,3})$/u.exec(text.trim()) ?? [];
  return digits === "" ? null : { before: before.trim().toLowerCase(), parts: digits.split(".").map(Number) };
}

/** Whether `b` is the number right after `a`: the same with its last part one up, or an earlier part one up and none but noughts behind it. */
function follows(a: Count | null, b: Count | null): boolean {
  if (a === null || b === null || a.before !== b.before) return false;
  const up = b.parts.findIndex((n, k) => n !== (a.parts[k] ?? 0));
  return up >= 0 && b.parts[up] === (a.parts[up] ?? 0) + 1 && b.parts.slice(up + 1).every((n) => n === 0);
}

/** An entry as its cells show it, from the list's first column on. */
type Entry = readonly string[];
/** A numbered entry may stand behind one other column. */
const COLUMNS = [0, 1];
/** So many cells beside the number tell one entry from another. */
const TELLING = 2;

/** Whether `put`, which stands where `gone` did, is another entry, and no more than half of the one gone is in it: a number set right leaves the rest. */
function isAnother(gone: Entry, put: Entry, column: number): boolean {
  const cells = gone.flatMap((text, k) => (k === column || text === "" ? [] : [text === put[k]]));
  return cells.length >= TELLING && cells.filter(Boolean).length * 2 <= cells.length;
}

/**
 * The column of the numbers where the newest entry of a list is written over. `old`: its three newest entries, the newest
 * first. `now`: the entry that stands in the place of the newest, and the two behind it.
 */
function over(old: readonly Entry[], now: readonly Entry[]): number | null {
  const [gone, next, third] = old;
  const [put, same, last] = now;
  if (gone === undefined || next === undefined || third === undefined || put === undefined || same === undefined || last === undefined) return null;
  const column = COLUMNS.find((c) => {
    const count = (e: Entry): Count | null => countOf(e[c] ?? "");
    return follows(count(third), count(next)) && follows(count(next), count(gone)) && follows(count(gone), count(put)) && same[c] === next[c] && last[c] === third[c] && isAnother(gone, put, c);
  });
  return column ?? null;
}

/** A cell that waits for its words: "[name]", "TBC", "...". */
export const WAITS: RegExp = /^(?:\[.*\]|<.*>|tb[acd]|n\/a|[-–—_.… ]+)$/iu;
/** So many filled cells tell a row of a list with no numbers from every other. */
const FILLED = 3;
const cellsIn = (e: Entry): number => e.filter((text) => text !== "").length;
/** The share of a row's filled cells that another row has in the same places. */
const shareOf = (row: Entry, other: Entry): number => row.filter((text, k) => text !== "" && text === other[k]).length / Math.max(1, cellsIn(row));

/**
 * Whether the last row of a list with no numbers is written over: the two before it stand as they stood, and new rows
 * follow them, two or more, of which none has more of it than a list's rows have in common. `news`: every row of the
 * list as it is now; `at`: that of the one before the last.
 */
function overAtFoot([gone, next, third]: readonly Entry[], news: readonly Entry[], at: number): boolean {
  if (gone === undefined || next === undefined || third === undefined || cellsIn(gone) < FILLED || gone.some((text) => WAITS.test(text))) return false;
  const put = [news[at + 1], news[at + 2]];
  const isRow = (e: Entry | undefined): boolean => e !== undefined && cellsIn(e) * 2 > cellsIn(gone) && !/^(?:sub)?total\b/iu.test(e.find((text) => text !== "") ?? "");
  const like = shareOf(next, third);
  return news[at]?.join("|") === next.join("|") && news[at - 1]?.join("|") === third.join("|") && put.every(isRow) && news.every((e) => shareOf(gone, e) <= Math.max(like, 1 / FILLED));
}

const foot = (at: string, gone: Entry): Finding => ({
  key: `written over ${at} ${gone.join("|")}`,
  at,
  seen: `the last row of the list as it was (${cut(gone.filter((text) => text !== "").join(", "), 90)}) is gone: the new rows begin in its place`,
  fix: "Put it back above them, unless the request asked for it to go",
  rank: 1,
});

const said = (entry: Entry, column: number): string => cut(entry.filter((text, k) => k !== column && text !== "").join(", "), 90);

function finding(at: string, gone: Entry, put: Entry, column: number, isLast: boolean): Finding {
  const [was, is] = [gone[column] ?? "", put[column] ?? ""];
  return {
    key: `written over ${at} ${gone.join("|")}`,
    at,
    seen: `the entry "${was}" (${said(gone, column)}) is gone: "${is}" was written over it`,
    fix: `Put "${was}" back as it was, ${isLast ? "above" : "below"} "${is}", unless the request asked for it to go`,
    rank: 1,
  };
}

const NEWEST = 3;

function overOn(was: WorkbookModel, old: SheetModel, now: WorkbookModel, sheet: SheetModel): Finding[] {
  if (sheet.kind !== "worksheet") return [];
  return regionsOf(old, was).flatMap((r): Finding[] => {
    const { first, last } = r.data;
    if (r.source === "form" || last - first + 1 < NEWEST) return [];
    const entry = (s: SheetModel, m: WorkbookModel, row: number): Entry =>
      Array.from({ length: r.range.right - r.range.left + 1 }, (_, k) => { const c = s.cells.get(row, r.range.left + k); return c === undefined || !isFilled(c) ? "" : shownText(c, m).shown.trim(); });
    return [1, -1].flatMap((step): Finding[] => {
      // The newest entry's row, and those behind it.
      const rows = Array.from({ length: NEWEST }, (_, k) => (step > 0 ? last - k : first + k));
      const next = rowsNow(old, sheet).now.get(rows[1] ?? 0);
      if (next === undefined) return [];
      const [olds, news] = [rows.map((row) => entry(old, was, row)), [next + step, next, next - step].map((row) => entry(sheet, now, row))];
      const column = over(olds, news);
      const [gone, put] = [olds[0], news[0]];
      if (gone === undefined || put === undefined) return [];
      if (column === null) {
        const to = rowsNow(old, sheet).now.get(last);
        const stands = to !== undefined && shareOf(gone, entry(sheet, now, to)) * 2 > 1;
        const lines = step < 0 || stands ? [] : sheet.cells.rowNumbers().map((row) => ({ row, cells: entry(sheet, now, row) }));
        return overAtFoot(olds, lines.map((l) => l.cells), lines.findIndex((l) => l.row === next)) ? [foot(`sheet "${sheet.name}", row ${String(next + 1)}`, gone)] : [];
      }
      const stands = sheet.cells.rowNumbers().some((row) => { const c = sheet.cells.get(row, r.range.left + column); return c !== undefined && isFilled(c) && shownText(c, now).shown.trim() === gone[column]; });
      return stands ? [] : [finding(`sheet "${sheet.name}", row ${String(next + step)}`, gone, put, column, step > 0)];
    });
  });
}

/** The entries of a workbook's lists that the next one was written over. */
export const overInBook = (was: WorkbookModel, now: WorkbookModel): Finding[] => [...sheetsNow(was, now)].flatMap(([old, sheet]) => overOn(was, old, now, sheet));

/** A table's rows as their cells read, but one with merged cells. */
function entriesOf(read: WordRead, t: WTable): Entry[] {
  const width = Math.max(...t.rows.map((r) => r.cells.length));
  return t.rows.flatMap((r) => (r.cells.length !== width ? [] : [r.cells.map((c) => c.blocks.flatMap((b) => (b.k === "p" ? [read.at.get(b.at)?.said ?? ""] : [])).join(" ").trim())]));
}

/** The entries of a Word file's tables that the next one was written over. */
export function overInWord(was: WordRead, now: WordRead): Finding[] {
  const tables = (read: WordRead): Entry[][] => tablesOf(read.view.wdoc.stories.find((s) => s.scope === "body")?.blocks ?? []).map((t) => entriesOf(read, t));
  const news = tables(now);
  return tables(was).flatMap((old): Finding[] =>
    [true, false].flatMap((isLast): Finding[] => {
      // Its head row counts for nothing: no number stands in it.
      const olds = isLast ? old.toReversed() : old.slice(old.findIndex((e) => COLUMNS.some((c) => countOf(e[c] ?? "") !== null)));
      const [gone, next] = olds;
      if (gone === undefined || next === undefined) return [];
      for (const table of news) {
        const rows = isLast ? table.toReversed() : table;
        const at = rows.findIndex((e) => e.join("|") === next.join("|"));
        const column = at < 1 ? null : over(olds, rows.slice(at - 1));
        const put = rows[at - 1];
        if (isLast && overAtFoot(olds, table, table.length - 1 - at)) return [foot(`the table "${cut(table[0]?.join(" ") ?? "", 40)}"`, gone)];
        if (column !== null && put !== undefined && !rows.some((e) => e[column] === gone[column])) return [finding(`the table "${cut(table[0]?.join(" ") ?? "", 40)}"`, gone, put, column, isLast)];
      }
      return [];
    }),
  );
}
