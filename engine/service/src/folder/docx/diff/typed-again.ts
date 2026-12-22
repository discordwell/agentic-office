// Lines typed again with no anchor and the very words of a block no other line holds, as in a text an agent wrote out
// anew, its parts in another order or not: each is that block's line, before what moved is asked (moves.ts) and before
// lines of like words are paired (repair.ts). Words found once among the lines and once among the blocks pair them, and
// from each pair on the lines beside it, down and up, while their words are the same. A table's rows pair with the
// rows of one table alone, by most of their cells where a column came or went.
import type { AnchorId } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { isNewTableLine } from "./apart.ts";
import type { Anchored, BaseEntry, BaseView } from "./base.ts";
import { isNested } from "./nested.ts";
import { alikeInOrder } from "./rows-alike.ts";
import type { Entry, Seq, Sink } from "./seq.ts";

/** A line's words, a row's cell by cell. */
const wordsOf = (line: Anchored): string =>
  line.kind === "block"
    ? tokensMatchText(line.text).trim()
    : line.kind === "row"
      ? line.cells.map((c) => c.map(tokensMatchText).join("\n").trim()).join("\t")
      : "";

/** Words enough that two lines of them are one paragraph: a heading's, or three words. */
const telling = (line: Anchored): boolean =>
  line.kind === "row" ||
  (line.kind === "block" &&
    (line.marker?.m === "heading" || wordsOf(line).split(/\s+/u).length >= 3));

/** The places of the pairs of `lines` and `blocks`, whose words are the same, by the line's. */
function pairsOf(lines: readonly Entry[], blocks: readonly BaseEntry[]): Map<number, number> {
  const [typed, had] = [lines.map((e) => wordsOf(e.line)), blocks.map((b) => wordsOf(b.line))];
  const once = (all: readonly string[]): Map<string, number> => {
    const at = new Map<string, number>();
    all.forEach((w, k) => at.set(w, at.has(w) ? -1 : k));
    return at;
  };
  const [typedOnce, hadOnce] = [once(typed), once(had)];
  const pairs = new Map<number, number>();
  const taken = new Set<number>();
  const pair = (k: number, j: number): boolean => {
    if (typed[k] === undefined || typed[k] !== had[j] || typed[k].trim() === "") return false;
    if (pairs.has(k) || taken.has(j)) return false;
    pairs.set(k, j);
    taken.add(j);
    return true;
  };
  for (const [w, k] of typedOnce)
    if (k >= 0 && telling((lines[k] as Entry).line)) pair(k, hadOnce.get(w) ?? -1);
  for (const step of [1, -1])
    for (const [k, j] of [...pairs]) for (let n = step; pair(k + n, j + n); n += step);
  return pairs;
}

/** The base's look on a line that types none, so that words alone leave a paragraph and a cell as they look. */
export function dressed(line: Anchored, was: Anchored): Anchored {
  if (line.kind === "block" && was.kind === "block")
    return line.meta.length > 0 ? line : { ...line, meta: was.meta };
  if (line.kind === "fixed" && was.kind === "fixed")
    return (line.meta ?? []).length > 0 || was.meta === undefined ? line : { ...line, meta: was.meta };
  if (line.kind !== "row" || was.kind !== "row") return line;
  const height = line.height ?? was.height;
  const tall = height === undefined ? line : { ...line, height };
  const bare =
    (line.fills ?? []).every((f) => f === null) &&
    (line.looks ?? []).flat(2).length === 0 &&
    (line.forms ?? []).flat().every((f) => f === null);
  const paragraphs =
    line.cells.length === was.cells.length &&
    line.cells.every((c, k) => c.length === was.cells[k]?.length);
  if (!bare || !paragraphs) return tall;
  const { looks, fills, forms } = was;
  return {
    ...tall,
    ...(looks === undefined ? {} : { looks }),
    ...(fills === undefined ? {} : { fills }),
    ...(forms === undefined ? {} : { forms }),
  };
}

function give(e: Entry, b: BaseEntry, out: Sink): void {
  e.base = b;
  e.again = true;
  e.line = dressed(e.line, b.line);
  out.notes.push({ note: "anchor_restored", at: e.line.at });
}

const isFree = (e: Entry): boolean => e.base === null && !e.refused && !e.moved;

/** A run of lines of one table as typed: its own line, where one heads it, and its rows. */
interface Rows {
  readonly head: Entry | null;
  readonly rows: readonly Entry[];
}
/** The runs of rows with no line of a table the file has among them, but for the lines of tables in their cells. */
function runsOf(seq: Seq): Rows[] {
  const runs: { head: Entry | null; rows: Entry[]; free: boolean }[] = [];
  let open: (typeof runs)[number] | null = null;
  for (const e of seq.entries) {
    if (isNested(e)) continue;
    if (e.line.kind === "row" && open !== null) open.rows.push(e);
    else if (e.line.kind === "row") runs.push((open = { head: null, rows: [e], free: true }));
    else if (isNewTableLine(e)) runs.push((open = { head: e, rows: [], free: true }));
    else if (e.base?.block.kind === "table") runs.push((open = { head: e, rows: [], free: false }));
    else open = null;
  }
  return runs.filter((r) => r.free && r.rows.every(isFree));
}

/** Whether enough rows pair for the run to be the table's: half of its own, or of the table's. */
const enough = (pairs: ReadonlyMap<number, number>, rows: number, had: number): boolean =>
  pairs.size > 0 && pairs.size * 2 >= Math.min(rows, had);

/** The rows of a run and of a table that are the same, or where too few are, those alike in order (rows-alike.ts). */
function rowPairs(rows: readonly Entry[], had: readonly BaseEntry[]): Map<number, number> {
  const same = pairsOf(rows, had);
  if (enough(same, rows.length, had.length)) return same;
  return alikeInOrder(
    rows.map((e) => e.line),
    had.map((b) => b.line),
  );
}

/** The tables typed again: half the rows of a run, or of the table, pair, and no other line is of that table. */
function tablesAgain(seq: Seq, missing: readonly BaseEntry[], out: Sink): void {
  const rowsOf = new Map<AnchorId, BaseEntry[]>();
  for (const b of missing)
    if (b.block.kind === "row" && b.line.kind === "row" && b.line.nested !== true)
      rowsOf.set(b.block.table, [...(rowsOf.get(b.block.table) ?? []), b]);
  const heads = missing.filter((b) => b.block.kind === "table" && b.line.kind === "fixed");
  for (const { head, rows } of runsOf(seq)) {
    const best = heads
      .filter((t) => rowsOf.has(t.anchor) && (head === null || sameTable(head.line, t.line)))
      .map((t) => {
        const had = rowsOf.get(t.anchor) ?? [];
        return { t, had, pairs: rowPairs(rows, had) };
      })
      .filter((x) => enough(x.pairs, rows.length, x.had.length))
      .sort((x, y) => y.pairs.size - x.pairs.size)[0];
    if (best === undefined) continue;
    if (head !== null) give(head, best.t, out);
    for (const [k, j] of best.pairs) give(rows[k] as Entry, best.had[j] as BaseEntry, out);
    rowsOf.delete(best.t.anchor);
  }
}

/** A table's line but for its count of rows and columns, which an agent that adds some may count anew. */
const uncounted = (raw: string): string => raw.replace(/ · \d+ rows? × \d+ columns?/u, "");
const sameTable = (a: Anchored, b: Anchored): boolean =>
  a.kind === "fixed" && b.kind === "fixed" && a.raw !== "⟦table⟧" && uncounted(a.raw) === uncounted(b.raw);

/** Gives each line typed again its block. */
export function typedAgain(view: BaseView, seq: Seq, out: Sink): void {
  if (!seq.entries.some((e) => isFree(e) && e.line.kind !== "fixed")) return;
  const there = new Set(seq.entries.flatMap((e) => (e.base === null ? [] : [e.base.anchor])));
  const missing = (view.groups.get(seq.group) ?? []).filter(
    (b) => !there.has(b.anchor) && !seq.spared.has(b.anchor) && !seq.movedAway.has(b.anchor),
  );
  if (missing.length === 0) return;
  tablesAgain(seq, missing, out);
  const lines = seq.entries.filter((e) => isFree(e) && e.line.kind === "block");
  const blocks = missing.filter((b) => b.line.kind === "block");
  for (const [k, j] of pairsOf(lines, blocks)) give(lines[k] as Entry, blocks[j] as BaseEntry, out);
}
