// A table typed as Markdown or as it reads, in a file where a row is `| Coble | 3 |`: the line of dashes under its header,
// which is no row, and rows with no bar at their ends. A Word file's own reader takes the dashes, whose colons align its
// columns (folder/docx/parse/ruled-table.ts), so there the line stays. A line of words may hold a | of its own, so only
// lines the folder did not lay out are read so: those right by a row of as many cells, those with a line of dashes under
// the first, and three or more alike in a row. Two alike and no more could be either, and are said.
import { headRule } from "@agentic-office/contracts/marks";

export interface TypedRows {
  /** Each line as it is read; null for a line of dashes. */
  readonly lines: readonly (string | null)[];
  /** The lines read as rows, and those of dashes left out, from 1. */
  readonly rows: readonly number[];
  readonly dashes: readonly number[];
  /** Lines alike that stand as words, from 1. */
  readonly unsure: readonly number[];
}

export interface Form {
  /** Whether the agent typed the line: the folder did not lay it out. */
  readonly typed: (line: string) => boolean;
  /** A row's line, with the anchor and the look it may start with. */
  readonly row: RegExp;
  /** A line that starts another form, a list's, a heading's, a piece's, so none of a table's rows. */
  readonly other: RegExp;
  /** The line a new table's rows stand under, where one is needed. */
  readonly head?: RegExp;
  /** The lines of dashes stay, for the reader that comes after. */
  readonly keepsDashes?: true;
}

const isRule = (line: string): boolean =>
  line.includes("|") && headRule(line.trim().replace(/^\||\|$/gu, "").split("|").map((c) => c.trim())) !== null;
const PART = /(?<!\\) \| /u;

/** How many cells the bars of a line part, a bar at either end and what a row's line has before its first aside. */
const cellsOf = (line: string, row: RegExp): number => line.replace(row, "").trim().replace(/^\| ?/u, "").replace(/ ?(?<!\\)\|$/u, "").split(PART).length;

const barred = (line: string): string => {
  const [, space = "", words = ""] = /^(\s*)(.*?)\s*$/u.exec(line) ?? [];
  return `${space}| ${words.replace(/^\| ?/u, "").replace(/ ?(?<!\\)\|$/u, "")} |`;
};

export function rowsTyped(lines: readonly string[], form: Form): TypedRows {
  const row = (k: number): boolean => form.row.test(lines[k] ?? "");
  const dashed = (k: number): boolean => {
    const l = lines[k] ?? "";
    return isRule(l) && form.typed(l);
  };
  /** A typed line of words that bars part, or a row's that lacks its last bar. */
  const loose = (k: number): boolean => {
    const l = lines[k] ?? "";
    if (!form.typed(l) || dashed(k) || cellsOf(l, form.row) < 2) return false;
    return form.row.test(l) ? !l.trimEnd().endsWith("|") : !form.other.test(l);
  };
  const out: { lines: (string | null)[]; rows: number[]; dashes: number[]; unsure: number[] } = { lines: [...lines], rows: [], dashes: [], unsure: [] };
  let k = 0;
  while (k < lines.length) {
    if (!row(k) && !loose(k)) {
      k++;
      continue;
    }
    // The lines from k on that are rows, or lines alike.
    let end = k + 1;
    while (end < lines.length && (row(end) || dashed(end) || loose(end))) end++;
    const at = Array.from({ length: end - k }, (_, i) => k + i);
    const words = at.filter(loose);
    const under = form.head?.test(lines[k - 1] ?? "") === true;
    const wide = new Set(at.filter((i) => !dashed(i)).map((i) => cellsOf(lines[i] ?? "", form.row)));
    const sure = at.some((i) => dashed(i) || (row(i) && !loose(i))) || under || words.length > 2;
    if (words.length > 0 && wide.size === 1 && sure)
      for (const i of words) {
        out.lines[i] = barred(lines[i] ?? "");
        out.rows.push(i + 1);
      }
    else if (words.length > 1) out.unsure.push(...words.map((i) => i + 1));
    for (const i of at)
      if (form.keepsDashes !== true && dashed(i) && i > k && out.lines[i - 1]?.trim().startsWith("|") !== false && form.row.test(out.lines[i - 1] ?? "")) {
        out.lines[i] = null;
        out.dashes.push(i + 1);
      }
    k = end;
  }
  return out;
}

/** "lines 3 to 5 and 9". */
export function linesSaid(ns: readonly number[]): string {
  const runs: [number, number][] = [];
  for (const n of ns) {
    const last = runs.at(-1);
    if (last?.[1] === n - 1) last[1] = n;
    else runs.push([n, n]);
  }
  const each = runs.map(([a, z]) => (a === z ? `${a}` : `${a} to ${z}`));
  return `line${ns.length === 1 ? "" : "s"} ${each.join(", ").replace(/, ([^,]+)$/u, " and $1")}`;
}

/** What a receipt says of the lines read. */
export function rowsSaid(read: TypedRows): string[] {
  const example = "`| Coble | 3 |`";
  return [
    ...(read.rows.length === 0 ? [] : [`${linesSaid(read.rows)}, typed with no bar at an end, read as a table's rows: a row starts and ends with one, ${example}`]),
    ...(read.dashes.length === 0 ? [] : [`${linesSaid(read.dashes)} of dashes left out: a table's first row is its header with no line under it`]),
    ...(read.unsure.length === 0 ? [] : [`${linesSaid(read.unsure)} stand as words with | in them: where a table's rows were meant, start and end each with a bar, ${example}`]),
  ];
}
