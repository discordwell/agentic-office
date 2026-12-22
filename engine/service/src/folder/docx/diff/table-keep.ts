// A table a save writes keeps whole on a page where it holds a few rows, as Word's keep with next on its rows holds it;
// a longer one keeps only its last two rows together, since kept whole it moves to a new page whole and can leave much
// of a page empty. Either stays with the line after it where that line is a short paragraph before the next heading or
// the end: a note that reads with the table, which a page break between them strands. The core keeps them only where
// the table fits on a page (core/ops/table-keep.ts), and keeps a new table's row before the last with the last. A table
// the save adds a row to keeps its row before the last with the last too, so it runs onto no page with one row there:
// that keep is the engine's (TableKeep), not a change of the agent's. One kept on one page is kept so with the rows it
// is given (wholeKeep). A save that only changes a table's words, widths
// or a row's look leaves its keeps as the file had them; one that deletes the last row, or the row before it, takes
// them to the rows the table has now (keepsLeft).
import type { PendingChange } from "@agentic-office/contracts";
import type { FolderChange, KeptRows } from "@agentic-office/contracts/folder";
import type { AnchorId, NewBlock, SetParagraph } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { pendingLine } from "@agentic-office/contracts/view";
import { keptWhole } from "../../../core/ops/table-keep.ts";
import { readAttach } from "../parse/attach.ts";
import { listedUnder } from "../render/attach.ts";
import { authorless } from "./attach-lines.ts";
import type { BaseEntry, BaseView } from "./base.ts";
import { HEADING_TAG, tagOf } from "./block.ts";
import { ALL, KEPT, LAST, readLook } from "./looks.ts";
import { rowsOf, type TableRun } from "./rows.ts";
import { isSectionLine } from "./section-lines.ts";
import type { Entry, Seq } from "./seq.ts";

/** A note of a few lines, as a table's note runs: more words read as text of its own. */
export const NOTE_WORDS = 50;

/** A heading's line: a # marker, or a tag naming a heading style or the Title. */
const isHeading = (e: Entry): boolean =>
  e.line.kind === "block" &&
  (e.line.marker?.m === "heading" || HEADING_TAG.test(tagOf(e.line.meta) ?? ""));

/** A short paragraph's line: no heading, no list item, a few words. */
function isNote(e: Entry | undefined): boolean {
  if (e === undefined || e.refused || e.line.kind !== "block" || e.line.marker !== null)
    return false;
  if (isHeading(e)) return false;
  const words = tokensMatchText(e.line.text)
    .split(/\s+/u)
    .filter((w) => w !== "").length;
  return words > 0 && words <= NOTE_WORDS;
}

/**
 * The keep of a new table of `rows` rows whose lines end before entry `end`: whole where it holds a few rows, and with
 * the note after it where one follows.
 */
export function keepOf(
  entries: readonly Entry[],
  end: number,
  rows: number,
): Pick<NewBlock, "kept" | "withNext"> {
  const after = entries[end + 1];
  const closes = after === undefined || isHeading(after) || isSectionLine(after.line);
  return {
    ...(keptWhole(rows) ? { kept: true as const } : {}),
    ...(isNote(entries[end]) && closes ? { withNext: true as const } : {}),
  };
}

/**
 * Whether a ↳ line under one of the table's rows accepts a row the session's own save added to the table: a change
 * listed there for a paragraph deleted before the table (carried) is none of the table's.
 */
function acceptsOwnRow(
  view: BaseView,
  attach: Seq["attach"],
  rows: ReadonlySet<AnchorId>,
): boolean {
  const listed = listedUnder(view.base);
  return attach.some((a) => {
    const fact = readAttach(a.raw);
    const row = a.owner !== null && rows.has(a.owner) ? view.base.blocks.get(a.owner) : undefined;
    if (row === undefined || fact.k !== "pending" || fact.verb !== "accept" || !fact.yours)
      return false;
    const words = authorless(a.raw);
    return listed(row.block).some(
      (p) =>
        p.kind === "row_insertion" &&
        p.carried !== true &&
        authorless(pendingLine(p).slice(2)) === words,
    );
  });
}

/** The row line a table's run ends on before its last, which keeps with the last. */
const penOf = (run: TableRun): Entry | undefined => run.rows.filter((e) => !e.refused).at(-2);

/** A row's height as the save leaves it: its line's, else the row's in the base. */
const rowHeight = (e: Entry) =>
  (e.line.kind === "row" ? e.line.height : undefined) ??
  (e.base?.line.kind === "row" ? e.base.line.height : undefined);

/**
 * A sheet of labels: every row of exact height. A page may break between any two of its rows, as the labels are cut
 * apart, and a row kept with the next would leave a sheet with a label's room empty.
 */
const isLabelSheet = (run: TableRun): boolean =>
  run.rows.every((e) => rowHeight(e)?.rule === "exact");

/**
 * Whether the row before the last, or `pen`, keeps its paragraphs through the save, and every row of the table its
 * cells: a paragraph the save takes out, or a column, takes no keep with it.
 */
function sameParagraphs(run: TableRun, pen: Entry | undefined = penOf(run)): boolean {
  const shape = (l: Entry["line"] | undefined): readonly number[] | null =>
    l?.kind === "row" && !(l.above ?? []).some((x) => x) ? l.cells.map((c) => c.length) : null;
  const now = shape(pen?.line);
  const was = shape(pen?.base?.line);
  const cells = run.rows.every((e) => {
    const b = e.base?.line;
    return (
      b === undefined ||
      b.kind !== "row" ||
      e.line.kind !== "row" ||
      b.cells.length === e.line.cells.length
    );
  });
  return cells && now !== null && was !== null && now.join() === was.join();
}

/**
 * The engine's keep of a table the save changes, by its rule: the row before the last kept with the last. Not the
 * agent's change, so no count, claim or listing of the agent's changes holds it; the save writes it with the first
 * change of the table it writes, which holds it back or reverts it with that change (plan/index.ts).
 */
export interface TableKeep {
  readonly table: AnchorId;
  /** What the receipt says of it; "whole", kept on one page as before, says nothing. */
  readonly how: KeptRows["how"] | "whole";
  /** The table, its rows and their cells' paragraphs as the base has them: the blocks a change of it names. */
  readonly blocks: ReadonlySet<AnchorId>;
  /** Keep with next, on or off, on the paragraphs of the rows the table has there (SetParagraph.rule). */
  readonly ops: readonly SetParagraph[];
  /** The new rows the save adds there, written kept with the next (NewBlock.kept). */
  readonly rows: ReadonlySet<FolderChange>;
}

/** The table, its rows and their cells' paragraphs. */
const blocksOf = (table: AnchorId, rows: readonly BaseEntry[]): ReadonlySet<AnchorId> =>
  new Set([table, ...rows.flatMap((b) => [b.anchor, ...(b.cells ?? []).flat()])]);

/**
 * The engine's keep, on or off, on the paragraphs of a row's cells, not on a table a cell holds. None on a row where
 * another person's change of a paragraph's properties is pending: the keep would be written over it.
 */
function setOn(view: BaseView, row: BaseEntry, keepWithNext: true | null): SetParagraph[] {
  const paras = (row.cells ?? []).flat().flatMap((a) => {
    const block = view.base.blocks.get(a)?.block;
    return block !== undefined && "text" in block ? [block] : [];
  });
  const theirs = (p: PendingChange): boolean =>
    !p.yours && (p.kind === "paragraph_format" || p.kind === "numbering");
  if (paras.some((b) => b.pending.some(theirs))) return [];
  return paras.map((b) => ({ op: "set_paragraph", anchor: b.anchor, keepWithNext, rule: true }));
}

/** The words of a table's line that keep its rows, as the file has the line and as the agent left it. */
function keepWords(head: Entry | undefined): { readonly was: string[]; readonly now: string[] } {
  const line = head?.base?.block.kind === "table" ? head : undefined;
  const shown = line?.base?.line;
  const all = shown?.kind === "fixed" ? (readLook(shown.meta ?? [], true).look?.words ?? []) : [];
  const keeps = (words: readonly string[]): string[] =>
    [KEPT, LAST, ALL].filter((w) => words.includes(w));
  return { was: keeps(all), now: keeps(line?.look?.words ?? []) };
}

/** A row the session's own tracked save added, still to be accepted: what the save writes in it goes with it. */
const isOwnNew = (row: BaseEntry): boolean =>
  row.block.kind === "row" &&
  row.block.pending.some((p) => p.kind === "row_insertion" && p.yours && p.carried !== true);

/**
 * What becomes of the keeps of a table that held its last two rows together where the save deletes one of the two.
 * The row now last is no longer kept with the line after the table, unless the row deleted from under it was. The
 * keep an earlier save gave the table by its rule goes with the last row it was for ("freed"); a table that keeps by
 * its own line holds the last two rows it has now ("held"). Null where nothing changes, or the line's keep words do.
 * A tracked deletion leaves its row in the file, whose keeps Reject needs: only new rows of the session's own change.
 */
function keepsLeft(
  view: BaseView,
  run: TableRun,
  head: Entry | undefined,
  base: readonly BaseEntry[],
  grew: boolean,
): Pick<TableKeep, "how" | "ops"> | null {
  const keeps = (b: BaseEntry | undefined): boolean =>
    b !== undefined && view.base.rowKeeps?.has(b.anchor) === true;
  const rows = run.rows.filter((e) => !e.refused);
  const [pen, last] = [rows.at(-2), rows.at(-1)];
  const [oldPen, oldLast] = [base.at(-2), base.at(-1)];
  const stays = (b: BaseEntry | undefined): boolean => rows.some((e) => e.base?.anchor === b?.anchor);
  const words = keepWords(head);
  if (!last?.base || !keeps(oldPen) || (stays(oldPen) && stays(oldLast))) return null;
  if (words.was.join() !== words.now.join() || isLabelSheet(run)) return null;
  const tracked = view.tracked === true;
  if (tracked && !base.slice(base.indexOf(last.base)).every(isOwnNew)) return null;
  const off =
    !stays(oldLast) && !keeps(oldLast) && keeps(last.base) && sameParagraphs(run, last);
  const ops = off ? setOn(view, last.base, null) : [];
  if (view.keptBefore?.has(run.table ?? ("" as AnchorId)) === true && !stays(oldLast) && !grew)
    return { how: "freed", ops };
  const own = pen?.base ?? null;
  const on = own !== null && !keeps(own) && sameParagraphs(run, pen) && (!tracked || isOwnNew(own));
  const all = on ? [...ops, ...setOn(view, own, true)] : ops;
  return all.length === 0 ? null : { how: "held", ops: all };
}

/**
 * The keeps the engine's rule sets on a table the save changes: those a new row brings (lastRowsKeep), and those of
 * the rows left where one is deleted (keepsLeft).
 */
export function rowsKeep(
  view: BaseView,
  group: string,
  run: TableRun,
  head: Entry | undefined,
  made: readonly FolderChange[],
  attach: Seq["attach"],
): TableKeep | null {
  if (run.table === null) return null;
  const base = rowsOf(view, group, run.table);
  const kept = lastRowsKeep(view, group, run, head, made, attach);
  const grew = made.some((c) => c.c === "rows" && c.change === "added" && c.like === undefined);
  const left = keepsLeft(view, run, head, base, grew);
  if (left === null) return kept;
  if (kept !== null) {
    const had = new Set(left.ops.map((op) => op.anchor));
    return { ...kept, ops: [...left.ops, ...kept.ops.filter((op) => !had.has(op.anchor))] };
  }
  return { table: run.table, blocks: blocksOf(run.table, base), rows: new Set(), ...left };
}

/**
 * The keep of a table its line says is kept on one page, which the save adds rows to: every row but the last with the
 * next, the new ones and, but in a tracked save, the one that was last.
 */
function wholeKeep(
  view: BaseView,
  run: TableRun,
  made: readonly FolderChange[],
): Pick<TableKeep, "how" | "ops" | "rows"> {
  const kept = run.rows.filter((e) => !e.refused).slice(0, -1);
  const fresh = new Set(kept.flatMap((e) => (e.base === null ? [e.line.at] : [])));
  const ops = kept.flatMap(({ base }, k) =>
    base === null || view.base.rowKeeps?.has(base.anchor) === true || !sameParagraphs(run, kept[k])
      ? []
      : setOn(view, base, true),
  );
  return {
    how: "whole",
    ops: view.tracked === true ? [] : ops,
    rows: new Set(made.filter((c) => c.c === "rows" && c.like === undefined && fresh.has(c.at))),
  };
}

/**
 * The keep a table the save adds a row to takes on its row before the last: a new row there is written kept, and a
 * row the table has takes keep with next where it does not keep yet; null where the save adds no row, or its line's
 * words set its keeps, or it takes out a paragraph of that row or a column. `made`: the changes the table's rows
 * made. A table an earlier save of the session kept is the agent's to keep or not: a keep taken off its line stays
 * off. A tracked save keeps only inside a new row: a keep on a row the table has would be no tracked change, which
 * Reject of the save's changes leaves. A save that accepts a row the session's own tracked save added (`attach`)
 * keeps the table as the direct save of that row does. A sheet of labels takes none (isLabelSheet).
 */
function lastRowsKeep(
  view: BaseView,
  group: string,
  run: TableRun,
  head: Entry | undefined,
  made: readonly FolderChange[],
  attach: Seq["attach"],
): TableKeep | null {
  const pen = penOf(run);
  if (run.table === null || pen === undefined || view.keptBefore?.has(run.table) === true)
    return null;
  if (isLabelSheet(run)) return null;
  const base = rowsOf(view, group, run.table);
  const blocks = blocksOf(run.table, base);
  const how = "kept" as const;
  const { was, now } = keepWords(head);
  const grew = made.some((c) => c.c === "rows" && c.change === "added" && c.like === undefined);
  if (grew && was.includes(KEPT) && now.includes(KEPT))
    return { table: run.table, blocks, ...wholeKeep(view, run, made) };
  const own = pen.base;
  if (own === null) {
    // A row moved within the table (its change's `like`) grows nothing: it keeps as its own row did.
    const row = made.find(
      (c): c is Extract<FolderChange, { c: "rows" | "column" }> =>
        c.c === "rows" && c.at === pen.line.at && c.like === undefined,
    );
    return row === undefined ? null : { table: run.table, how, blocks, ops: [], rows: new Set([row]) };
  }
  const accepts = acceptsOwnRow(view, attach, blocks);
  if (view.tracked === true && !accepts) return null;
  if (!grew && !accepts) return null;
  if (now.some((w) => !was.includes(w))) return null;
  const at = base.findIndex((b) => b.anchor === own.anchor);
  const keeps =
    was.includes(ALL) ||
    (was.includes(KEPT) && at < base.length - 1) ||
    (was.includes(LAST) && at === base.length - 2);
  if (keeps || !sameParagraphs(run)) return null;
  const ops = setOn(view, own, true);
  return ops.length === 0 ? null : { table: run.table, how, blocks, ops, rows: new Set() };
}
