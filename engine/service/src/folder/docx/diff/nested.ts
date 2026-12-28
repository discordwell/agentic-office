// A table in a cell of a table of the body has lines of its own (render/body.ts): its ⟦table · …⟧ line and its rows,
// indented under the row whose cell holds it, and that cell shows ⟦table⟧ where it sits among its paragraphs. Its rows
// pair, change, come and go as any table's (rows.ts), in runs of their own that never cut the outer table's run. The
// table is deleted by its ⟦table⟧ and all its lines together, and with the row that holds it. A save cannot make one
// yet. What would leave the lines and the cells saying two things is refused, with what to write.
import type { InlineToken } from "@agentic-office/contracts";
import type { FolderProblem } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { INDENT, TABLE_HERE } from "../render/lines.ts";
import { isNewTableLine } from "./apart.ts";
import type { BaseEntry, BaseView } from "./base.ts";
import type { BlockContext } from "./block.ts";
import type { Collect } from "./collect.ts";
import { lineText } from "./line.ts";
import { problem, tableShape } from "./problems.ts";
import { diffTable, type TableRun } from "./rows.ts";
import { isOwn, type Entry, type Seq } from "./seq.ts";

/** A line of a table in a cell: indented in the base, or as written where it is new. */
export const isNested = (e: Entry): boolean => {
  const l = e.base?.line ?? e.line;
  return (l.kind === "row" || l.kind === "fixed") && l.nested === true;
};

export type RunAt = TableRun & { readonly first: number };
type Run = { table: AnchorId | null; rows: Entry[]; first: number; nested?: true };

/**
 * The table runs of entries `from` to `to`: each table's lines, a new row going with the run above it and a new table
 * starting after a line that parts two (apart.ts). A table in a cell's lines make a run of their own, after which the
 * outer table's run goes on.
 */
export function tableRuns(
  entries: readonly Entry[],
  from: number,
  to: number,
  parted: ReadonlySet<Entry>,
): RunAt[] {
  const runs: Run[] = [];
  let outer: Run | undefined;
  let inner: Run | undefined;
  for (let k = from; k < to; k++) {
    const e = entries[k] as Entry;
    const b = e.base?.block;
    const table = b?.kind === "table" ? b.anchor : b?.kind === "row" ? b.table : undefined;
    const nested = isNested(e);
    if (!nested) inner = undefined;
    let cur = nested ? inner : outer;
    if (table !== undefined && cur?.table !== table) cur = undefined;
    // A new table's own line starts it.
    else if (!nested && table === undefined && (parted.has(e) || isNewTableLine(e)))
      cur = undefined;
    if (cur === undefined) {
      cur = { table: table ?? null, rows: [], first: k, ...(nested ? { nested: true } : {}) };
      runs.push(cur);
    }
    if (nested) inner = cur;
    else outer = cur;
    if (e.line.kind === "row") cur.rows.push(e);
  }
  return runs;
}

/**
 * A table in a cell's run against its base, as any table's (rows.ts), but never replaced by a new table nor kept by
 * the engine's rule; what a refusal says to write is indented as the lines it names.
 */
export function diffNested(
  view: BaseView,
  group: string,
  run: TableRun,
  ctx: BlockContext,
  out: Collect,
): void {
  const from = out.problems.length;
  diffTable(view, group, run, ctx, out);
  out.problems.forEach((p, k) => {
    if (k >= from && p.instead !== null && /^\{[0-9a-z]{6}\} \| /u.test(p.instead))
      out.problems[k] = { ...p, instead: p.instead.replace(" | ", ` ${INDENT}| `) };
  });
}

/** A table in a cell in the base: its line, the row whose cell holds it, that cell's place, and its rows. */
interface Nest {
  readonly table: BaseEntry;
  readonly holder: BaseEntry;
  readonly place: number;
  readonly rows: readonly BaseEntry[];
}

function nestsOf(view: BaseView, group: string): Nest[] {
  const base = view.groups.get(group) ?? [];
  return base.flatMap((t) => {
    if (t.line.kind !== "fixed" || t.line.nested !== true) return [];
    const holder = base.find((r) => (r.cells ?? []).some((c) => c.includes(t.anchor)));
    const place = (holder?.cells ?? []).findIndex((c) => c.includes(t.anchor));
    const rows = base.filter((r) => r.block.kind === "row" && r.block.table === t.anchor);
    return holder === undefined ? [] : [{ table: t, holder, place, rows }];
  });
}

const isToken = (part: readonly InlineToken[]): boolean =>
  part.length === 1 && part[0]?.t === "atom" && part[0].token === TABLE_HERE;

/** A cell paragraph of the base that is a table with lines of its own: its ⟦table⟧ is not its deletion (cells.ts). */
export const hasLines = (view: BaseView, anchor: AnchorId): boolean => {
  const l = view.entries.get(anchor)?.line;
  return l?.kind === "fixed" && l.nested === true;
};

const NEW =
  "A save cannot make a table in a cell yet: write its words as the cell's lines, ¶ between, or as a table of its own after this one, an empty line before it.";
const BETWEEN =
  "This new line would stand between a row and the lines of the tables in its cells: write it after those lines.";

/** Refuses a line, which so writes nothing and takes no block with it. */
function refuse(e: Entry, said: string, instead: string | null, out: Collect): void {
  if (e.refused) return;
  out.problems.push(problem(tableShape(said), e.line.at, lineText(e.line), instead));
  e.refused = true;
}

/**
 * A new row indented with no table in a cell above it, and a new line between a row and the lines of the tables in
 * its cells: refused, as the save would write them elsewhere than they stand.
 */
function strays(seq: Seq, out: Collect): void {
  let open = false;
  let between: Entry[] = [];
  for (const e of seq.entries) {
    if (!isNested(e)) {
      open = false;
      between = e.base === null ? [...between, e] : [];
      continue;
    }
    if (e.base !== null) {
      for (const s of between) refuse(s, BETWEEN, null, out);
      open = true;
    } else if (!open) refuse(e, NEW, null, out);
    between = [];
  }
}

/** Holds a table's deletion whose ⟦table⟧ stays in its cell, and says so at its line. */
function tokenStays(n: Nest, row: Entry, held: Set<AnchorId>, out: Collect): void {
  for (const b of [n.table, ...n.rows]) held.add(b.anchor);
  const said = `The ⟦table⟧ in cell ${n.place + 1} of line ${row.line.at.line} shows the table of {${n.table.anchor}}: take it out of the cell too to delete the table, or put the table's lines back.`;
  const p = problem(tableShape(said), n.table.line.at, null, lineText(n.table.line));
  out.problems.push(p);
  out.pinned.set(p, n.table.anchor);
}

const COLUMNS =
  "This row's cells hold tables with lines of their own, so a save cannot add or delete a column of this table yet: write the row as it was.";

/**
 * Each row line's cells against the tables with lines of their own its base cells hold; a column added or deleted
 * where a cell holds one is refused, as it would move the tables' cells.
 */
function cells(nests: readonly Nest[], seq: Seq, away: (n: Nest) => boolean, held: Set<AnchorId>, out: Collect): void {
  for (const e of seq.entries) {
    if (e.refused || e.line.kind !== "row") continue;
    const line = e.line;
    const was = e.base?.line;
    if (was?.kind === "row" && was.cells.length !== line.cells.length && nests.some((n) => n.holder.anchor === e.base?.anchor)) {
      refuse(e, COLUMNS, lineText(was), out);
      continue;
    }
    line.cells.forEach((parts, k) => {
      const here = nests.filter((n) => n.holder.anchor === e.base?.anchor && n.place === k);
      const kept = here.filter((n) => !away(n));
      const shown = parts.filter(isToken).length;
      const taken = here.filter(away);
      if (shown < kept.length)
        refuse(
          e,
          `Cell ${k + 1} shows the table of {${kept[0]?.table.anchor ?? ""}} as ⟦table⟧ where it sits: put ⟦table⟧ back, or delete the table's lines too to delete it.`,
          e.base === null ? null : lineText(e.base.line),
          out,
        );
      else if (shown > kept.length && taken.length === 0) refuse(e, NEW, null, out);
      else if (shown > kept.length) for (const n of taken) tokenStays(n, e, held, out);
    });
  }
}

/**
 * Checks each table in a cell against the cell that shows it, before the walk, and returns the blocks the deletions
 * take: a table whose row is deleted goes with it, not on its own; one whose ⟦table⟧ or whose lines alone were taken
 * out stays, and the line that says so is refused.
 */
export function nestedLines(
  view: BaseView,
  seq: Seq,
  deleted: readonly BaseEntry[],
  out: Collect,
): BaseEntry[] {
  const from = out.problems.length;
  strays(seq, out);
  const gone = new Set(deleted.map((b) => b.anchor));
  const held = new Set<AnchorId>();
  const nests = nestsOf(view, seq.group);
  const away = (n: Nest): boolean => [n.table, ...n.rows].every((b) => gone.has(b.anchor));
  for (const n of nests) {
    if (!gone.has(n.holder.anchor)) continue;
    if (away(n)) {
      for (const b of [n.table, ...n.rows]) held.add(b.anchor);
      continue;
    }
    held.add(n.holder.anchor);
    const said = `This row's cell ${n.place + 1} holds the table of {${n.table.anchor}}: delete its lines with the row to delete both, or put the row back.`;
    const p = problem(tableShape(said), n.holder.line.at, null, lineText(n.holder.line));
    out.problems.push(p);
    out.pinned.set(p, n.holder.anchor);
  }
  // A row's own line shows each table its cells hold, and none is gone.
  const asWas = (e: Entry): boolean => gone.size === 0 && isOwn(e);
  cells(nests, { ...seq, entries: seq.entries.filter((e) => !asWas(e)) }, away, held, out);
  inOrder(seq, out.problems, from);
  return deleted.filter((b) => !held.has(b.anchor));
}

/** The problems from `from` on in the order of their lines, file by file as the lines come. */
function inOrder(seq: Seq, problems: FolderProblem[], from: number): void {
  const files = [...new Set(seq.entries.map((e) => e.line.at.file))];
  const key = (p: FolderProblem): number =>
    p.at === null ? Number.MAX_SAFE_INTEGER : files.indexOf(p.at.file) * 1e7 + p.at.line;
  problems.splice(from, problems.length - from, ...problems.slice(from).sort((a, b) => key(a) - key(b)));
}
