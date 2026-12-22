// The lines of a piece's block typed or copied with no anchors, against the block of the piece they are a copy of: each
// line paired with the one it stands for, in order, whatever of its words, facts or box changed, and given its anchors.
// A line with no pair is a new one; one of the piece's with none is left out by the copy.
import { pieceHeadOf, type InchBox } from "@agentic-office/service/ao/deck";
import { isMeasured } from "./facts.ts";
import { nameOf } from "./kinds.ts";

const ANCHOR = /\{[a-z0-9]+\} ?/gu;
const HEAD = /^(\s*)(?:\{[a-z0-9]+\} ?)?(.*)$/u;
export const isRow = (line: string): boolean => /^\s*\|.*\|\s*$/u.test(line);

/** A block's lines that hold what the piece is: no ⚑ line and no empty one, the piece's own line at the left edge. */
export function blockOf(lines: readonly string[]): string[] {
  const indent = /^\s*/u.exec(lines[0] ?? "")?.[0].length ?? 0;
  return lines.filter((l) => l.trim() !== "" && !/^\s*⚑/u.test(l)).map((l) => l.slice(indent));
}

/** The box a piece's line gives; null for a line that is no piece's. */
export const boxOn = (line: string): InchBox | null => pieceHeadOf(bare(line)).box;

const bare = (line: string): string => HEAD.exec(line)?.[2] ?? line;

/** A connector's name, `arrow from {a} right to {b} left`, which says what it joins and not what it is. */
const JOINS = /^(?:arrow|double arrow|line) (?:from|to) .*$/u;

/** A line's words with the ends of the connector `own` names, where they are the same but for the anchors. */
function endsOf(words: string, own: string): string {
  const [label, mine] = [own, words].map((s) => s.split(" · ")[0] ?? "") as [string, string];
  return JOINS.test(label) && mine === label.replace(ANCHOR, "") ? `${label}${words.slice(mine.length)}` : words;
}

/** What a line is: a piece's by its depth and kind, a table's row, a line of one key, or a paragraph. */
function classOf(line: string): string {
  if (isRow(line)) return "|";
  const key = /^\s*(alt title|alt|title|categories|series|labels|legend):/u.exec(line)?.[1];
  if (key !== undefined) return `${key}:`;
  const p = pieceHeadOf(bare(line));
  if (p.box === null) return "words";
  return `${/^\s*/u.exec(line)?.[0].length ?? 0} ${nameOf(p).replace(/ ".*"$/u, "").replace(JOINS, "connector")}`;
}

/** Pairs of indexes, in order, of `a`'s and `b`'s items, the highest sum of `score`, which is 0 for no pair. */
function paired(a: number, b: number, score: (i: number, j: number) => number): [number, number][] {
  const best = Array.from({ length: a + 1 }, () => Array.from({ length: b + 1 }, () => 0));
  const at = (i: number, j: number): number => best[i]?.[j] ?? 0;
  const both = (i: number, j: number): number => (score(i, j) === 0 ? 0 : score(i, j) + at(i + 1, j + 1));
  for (let i = a - 1; i >= 0; i--)
    for (let j = b - 1; j >= 0; j--)
      (best[i] as number[])[j] = Math.max(at(i + 1, j), at(i, j + 1), both(i, j));
  const out: [number, number][] = [];
  for (let i = 0, j = 0; i < a && j < b;)
    if (both(i, j) > 0 && both(i, j) === at(i, j)) out.push([i++, j++]);
    else if (at(i + 1, j) === at(i, j)) i++;
    else j++;
  return out;
}

/** A row's cells as they stand between its bars, each without its anchor. */
const cellsOf = (row: string): string[] =>
  row.trim().split(/(?<!\\)\|/u).slice(1, -1).map((c) => c.replace(ANCHOR, "").trim());

/** Each line of `mine` with the line of `own` it stands for, both blocks as blockOf gives them. */
export const pairedLines = (mine: readonly string[], own: readonly string[]): [number, number][] =>
  paired(mine.length, own.length, (i, j) => {
    const [a, b] = [mine[i] ?? "", own[j] ?? ""];
    if (classOf(a) !== classOf(b)) return 0;
    if (!isRow(a)) return bare(a) === bare(b) ? 4 : 1;
    const theirs = new Set(cellsOf(b).filter((c) => c !== ""));
    return 1 + (4 * cellsOf(a).filter((c) => theirs.has(c)).length) / Math.max(1, cellsOf(a).length);
  });

/** A row with the anchor `of` gives each of its cells, by its place; none where it gives none. */
function rowWith(row: string, of: (cell: number) => string | undefined): string {
  const [open = "", ...cells] = row.split(/(?<!\\)\|/u);
  const last = cells.pop() ?? "";
  const put = cells.map((c, k) => {
    const words = c.replace(ANCHOR, "").trim();
    const a = of(k);
    return a === undefined ? ` ${words} ` : ` {${a}} ${words} `;
  });
  return `${open}|${put.join("|")}|${last}`;
}

/** The anchor each of a row's cells starts with. */
const cellAnchors = (row: string): (string | undefined)[] =>
  row.trim().split(/(?<!\\)\|/u).slice(1, -1).map((c) => /^ ?\{([a-z0-9]+)\}/u.exec(c)?.[1]);

/** The block `mine` with the anchors of the lines of `own` its lines stand for, and no other. */
export function anchoredAs(mine: readonly string[], own: readonly string[]): string[] {
  const pairs = pairedLines(mine, own);
  const rows = pairs.filter(([i]) => isRow(mine[i] ?? "")).map(([i, j]) => [mine[i] ?? "", own[j] ?? ""] as const);
  const [n, m] = [cellsOf(rows[0]?.[0] ?? "").length, cellsOf(rows[0]?.[1] ?? "").length];
  // One pairing of the columns for every row, by the cells they share.
  const columns = new Map(
    n === m
      ? Array.from({ length: n }, (_, k) => [k, k] as const)
      : paired(n, m, (i, j) => 1 + 4 * rows.filter(([a, b]) => cellsOf(a)[i] === cellsOf(b)[j]).length),
  );
  const of = new Map(pairs);
  return mine.map((line, i) => {
    const own_ = own[of.get(i) ?? -1];
    if (isRow(line)) {
      const anchors = own_ === undefined ? [] : cellAnchors(own_);
      return rowWith(line, (k) => anchors[columns.get(k) ?? -1]);
    }
    const [, indent = "", words = ""] = HEAD.exec(line) ?? [];
    const a = own_ === undefined ? undefined : /^\s*\{([a-z0-9]+)\}/u.exec(own_)?.[1];
    return a === undefined ? `${indent}${words}` : `${indent}{${a}} ${endsOf(words, bare(own_ ?? ""))}`;
  });
}

/** How alike two blocks are by the kinds and looks of their pieces, 0 to 1: 0 where they hold other pieces. */
export function likeness(mine: readonly string[], own: readonly string[]): number {
  const pieces = (ls: readonly string[]): string[] => ls.filter((l) => boxOn(l) !== null);
  const [a, b] = [pieces(mine), pieces(own)];
  if (a.length !== b.length || a.some((l, i) => classOf(l) !== classOf(b[i] ?? ""))) return 0;
  const shares = a.map((l, i) => {
    const [x, y] = [l, b[i] ?? ""].map((s) => new Set(pieceHeadOf(bare(s)).facts.filter((f) => !isMeasured(f)))) as [
      Set<string>,
      Set<string>,
    ];
    const all = Math.max(x.size, y.size);
    return all === 0 ? 1 : [...x].filter((f) => y.has(f)).length / all;
  });
  return shares.reduce((s, x) => s + x, 0) / Math.max(1, shares.length);
}

/** How many lines two blocks share as they are, but for their anchors. */
export const sameLines = (mine: readonly string[], own: readonly string[]): number =>
  pairedLines(mine, own).filter(([i, j]) => (mine[i] ?? "").replace(ANCHOR, "") === (own[j] ?? "").replace(ANCHOR, "")).length;
