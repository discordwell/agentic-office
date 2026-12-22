// Two lines that name one cell below a line the save inserts, and say two things: one may be the row's the insert
// moves, in the number the save leaves it, and the other the folder's own line for the row of that number. Where their
// words do not tell (readings.ts), nothing of that row is written, and a row between the insert and it that no line
// names keeps what it holds, as its lines may be the ones given another number. The receipt gives the lines to write.
import { columnLetters } from "@agentic-office/types";
import { mapped } from "./changed.ts";
import type { Problem } from "./edits.ts";
import { lineAt, shifted } from "./either-way.ts";
import { keyed, laidOut, lineKey, newLinesOf, type Keyed, type NewLines } from "./new-lines.ts";
import { backOf } from "./ops-back.ts";
import type { Parsed } from "./parse.ts";
import { groupsOf, insertsOf, quoted, rowOf, type Insert } from "./row-groups.ts";
import type { Placed, SheetLayout } from "./sheet.ts";
import { writtenPart } from "./text.ts";

/** The layout's line as the file holds it unchanged. */
export function asLaidOut(e: Placed): Parsed {
  if (e.kind === "cell") return { kind: "cell", line: 0, key: e.key, row: e.row, col: e.col, text: e.text };
  if (e.kind === "row") return { kind: "row", line: 0, row: e.row, cells: [...e.cells] };
  if (e.kind === "range") return { kind: "range", line: 0, key: e.key, area: e.area, text: e.formula };
  const author = e.author.trim() === "" ? null : e.author.trim();
  return { kind: "note", line: 0, row: e.row, col: e.col, author, text: e.text, ...(e.link === true ? { link: true } : {}) };
}

/** The one row an entry's cells are on, or null. */
const rowOfEntry = (e: Placed): number | null =>
  e.kind !== "range" ? e.row : e.area.top === e.area.bottom ? e.area.top : null;

/** What a line says, for telling two lines for one cell apart. */
const said = (p: Keyed): string =>
  p.kind === "row" ? p.cells.map(writtenPart).join("|") : writtenPart(p.text.trim());

const lines = (ps: readonly Keyed[]): string => {
  const [a, z] = [ps[0]?.line ?? 0, ps.at(-1)?.line ?? 0];
  return a === z ? `line ${a}` : `lines ${a} to ${z}`;
};

/** The lines that name one row, in runs that each name a cell once. */
function runsOf(ps: readonly Keyed[]): Keyed[][] {
  const out: Keyed[][] = [];
  let keys = new Set<string>();
  for (const p of ps) {
    const key = lineKey(p);
    if (out.length === 0 || keys.has(key)) {
      out.push([]);
      keys = new Set();
    }
    out.at(-1)?.push(p);
    keys.add(key);
  }
  return out;
}

/** Each row or column a run of lines may mean, by its name, with the lines that write it once the save is done. */
function waysOf(run: readonly Keyed[], nl: NewLines, sheet: string): string {
  const ways = new Map<string, string[]>();
  const way = (whose: string, line: string | null): void => {
    if (line !== null) ways.set(whose, [...(ways.get(whose) ?? []), `\`${line.trim()}\``]);
  };
  for (const p of run) {
    const row = p.kind === "range" ? p.area.top : p.row;
    const col = p.kind === "range" ? p.area.left : p.kind === "row" ? null : p.col;
    const axis = mapped(row, "rows", nl.ops) !== row || col === null ? "rows" : "cols";
    const [what, name, n] =
      axis === "rows" ? (["row", String, row] as const) : (["column", columnLetters, col ?? 1] as const);
    const back = backOf(nl.ops, sheet, axis);
    const was = back.laid(n);
    way(was === null ? `the new ${what}` : `the ${what} that was ${name(was)}`, quoted(p));
    if (was !== n)
      way(
        `the ${what} that was ${name(n)}`,
        lineAt(p, axis, (x) => mapped(x, axis, nl.ops), shifted(nl.ops, sheet)),
      );
  }
  return [...ways].map(([whose, ls]) => `${ls.join(", ")} for ${whose}`).join(", or ");
}

/** The rows and column ranges the file names twice below an insert, with two things said of one cell. */
function twice(parsed: readonly Parsed[], nl: NewLines): { rows: Set<number>; ranges: Set<string> } {
  const out = { rows: new Set<number>(), ranges: new Set<string>() };
  const first = new Map<string, Keyed>();
  const moves = (p: Keyed): boolean => {
    const [row, col] = p.kind === "range" ? [p.area.bottom, p.area.right] : [p.row, p.kind === "row" ? 0 : p.col];
    return nl.added.some((a) => (a.axis === "rows" ? row : col) > a.after);
  };
  for (const p of parsed) {
    if (!keyed(p) || nl.fills.has(p.line)) continue;
    const key = lineKey(p);
    const was = first.get(key);
    if (was === undefined) first.set(key, p);
    else if (said(was) !== said(p) && moves(p)) {
      const row = rowOf(p);
      if (row === null) out.ranges.add(key);
      else out.rows.add(row);
    }
  }
  return out;
}

/** The file's lines with each row it names twice as laid out, and what the receipt says of each. */
export function namedTwice(
  path: string,
  sheet: string,
  parsed: readonly Parsed[],
  base: SheetLayout,
  text: readonly string[],
): { readonly parsed: readonly Parsed[]; readonly nl: NewLines; readonly problems: readonly Problem[] } {
  const nl = newLinesOf(parsed, base, text);
  const { rows, ranges } = twice(parsed, nl);
  if (rows.size === 0 && ranges.size === 0) return { parsed, nl, problems: [] };
  const own = (p: Parsed): p is Keyed => keyed(p) && !nl.fills.has(p.line);
  // A row that only changed lines right under an insert line name is the new row there, not the row laid out.
  const [named, seen] = [new Set<number>(), new Set<Insert>()];
  for (const g of groupsOf(parsed, base, insertsOf(parsed))) {
    const u = g.under;
    const news = u !== null && !seen.has(u) && g.row > u.after && g.row <= u.after + u.count;
    if (u !== null) seen.add(u);
    if (g.lines.some(own) && !(news && g.lines.some((p) => !laidOut(p, base)))) named.add(g.row);
  }
  const from = Math.min(...nl.added.flatMap((a) => (a.axis === "rows" ? [a.after] : [])));
  const entries = [...base.entries.values()];
  const deleted = (row: number): boolean =>
    parsed.some(
      (p) =>
        p.kind === "structure" && p.op.verb === "delete" && p.op.axis === "rows" && p.op.first <= row && row <= p.op.last,
    );
  // The rows no line names between the insert and the last row named twice, but those a delete line deletes.
  const kept = new Set(
    entries.flatMap((e) => {
      const row = rowOfEntry(e);
      const between = row !== null && row > from && row < Math.max(...rows);
      return between && !named.has(row) && !deleted(row) ? [row] : [];
    }),
  );
  const gone = (p: Parsed): boolean => own(p) && (rows.has(rowOf(p) ?? 0) || (rowOf(p) === null && ranges.has(lineKey(p))));
  const out: Parsed[] = [];
  const put = new Set<string>();
  const back = (which: (e: Placed) => boolean): void => {
    for (const e of entries)
      if (which(e) && !put.has(e.key)) {
        put.add(e.key);
        out.push(asLaidOut(e));
      }
  };
  for (const p of parsed) {
    if (own(p)) {
      const row = rowOf(p);
      if (row !== null) back((e) => kept.has(rowOfEntry(e) ?? 0) && (rowOfEntry(e) ?? 0) < row);
      if (gone(p)) {
        back((e) => (row === null ? e.key === lineKey(p) : rowOfEntry(e) === row));
        continue;
      }
    }
    out.push(p);
  }
  // The rows kept are none the save deletes, so where it leaves each row is read from the lines with them in.
  const now = newLinesOf(out, base, text);
  const problems: Problem[] = [];
  const say = (name: string, ps: readonly Keyed[], still: string): void => {
    const runs = runsOf(ps);
    const changed = runs.filter((run) => run.some((p) => !laidOut(p, base)));
    const write = changed.map((run) => waysOf(run, now, sheet)).join("; and ");
    problems.push({
      file: path,
      line: changed[0]?.[0]?.line ?? null,
      text: changed.flatMap((run) => run.map(quoted)).join("; "),
      why: `${name} is named twice, by ${runs.map(lines).join(" and by ")}, so nothing of it is written${still}, and the folder shows it anew: write ${write}`,
      anew: true,
    });
  };
  for (const row of rows) {
    const near = [...kept].filter((r) => r < row).toSorted((a, b) => a - b);
    const still =
      near.length === 0
        ? ""
        : near.length === 1
          ? `, row ${near[0]}, which no line names, keeps what it holds`
          : `, rows ${near.join(", ")}, which no line names, keep what they hold`;
    say(`row ${row}`, parsed.filter((p): p is Keyed => own(p) && rowOf(p) === row), still);
  }
  for (const key of ranges)
    say(key, parsed.filter((p): p is Keyed => own(p) && rowOf(p) === null && lineKey(p) === key), "");
  return { parsed: out, nl: now, problems };
}
