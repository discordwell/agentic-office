// A table a save writes keeps whole on a page where it holds a few rows, as Word's keep with next on its rows holds it;
// a longer one keeps only its last two rows together, since kept whole it moves to a new page whole and can leave much
// of a page empty. Either stays with the line after it where that line is a short paragraph before the next heading or
// the end: a note that reads with the table, which a page break between them strands. The core keeps them only where
// the table fits on a page (core/ops/table-keep.ts), and keeps a new table's row before the last with the last. A table
// the save adds a row to keeps its row before the last with the last too, so it runs onto no page with one row there:
// that keep is the engine's (TableKeep), not a change of the agent's. A save that only changes a table's words, widths
// or a row's look, or deletes a row, leaves its keeps as the file had them.
import type { FolderChange } from "@agentic-office/contracts/folder";
import type { AnchorId, NewBlock, SetParagraph } from "@agentic-office/types";
import { tokensMatchText } from "@agentic-office/contracts/marks";
import { pendingLine } from "@agentic-office/contracts/view";
import { keptWhole } from "../../../core/ops/table-keep.ts";
import { readAttach } from "../parse/attach.ts";
import { listedUnder } from "../render/attach.ts";
import { authorless } from "./attach-lines.ts";
import type { BaseView } from "./base.ts";
import { HEADING_TAG, tagOf } from "./block.ts";
import { ALL, KEPT, LAST, readLook } from "./looks.ts";
import { rowsOf, type TableRun } from "./rows.ts";
import { isSectionLine } from "./section-lines.ts";
import type { Entry, Seq } from "./seq.ts";
import { textAt } from "./row-new.ts";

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
 * Whether the row before the last keeps its paragraphs through the save, and every row of the table its cells: a
 * paragraph the save takes out, or a column, takes no keep with it.
 */
function sameParagraphs(run: TableRun): boolean {
  const shape = (l: Entry["line"] | undefined): readonly number[] | null =>
    l?.kind === "row" && !(l.above ?? []).some((x) => x) ? l.cells.map((c) => c.length) : null;
  const pen = penOf(run);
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
  /** The table, its rows and their cells' paragraphs as the base has them: the blocks a change of it names. */
  readonly blocks: ReadonlySet<AnchorId>;
  /** Keep with next on the paragraphs of the row the table has there (SetParagraph.rule). */
  readonly ops: readonly SetParagraph[];
  /** The new row the save adds there, written kept with the next (NewBlock.kept); null where the table has it. */
  readonly row: Extract<FolderChange, { c: "rows" | "column" }> | null;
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
export function lastRowsKeep(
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
  const blocks = new Set([
    run.table,
    ...base.flatMap((b) => [b.anchor, ...(b.cells ?? []).flat()]),
  ]);
  const own = pen.base;
  if (own === null) {
    // A row moved within the table (its change's `like`) grows nothing: it keeps as its own row did.
    const row = made.find(
      (c): c is Extract<FolderChange, { c: "rows" | "column" }> =>
        c.c === "rows" && c.at === pen.line.at && c.like === undefined,
    );
    return row === undefined ? null : { table: run.table, blocks, ops: [], row };
  }
  const accepts = acceptsOwnRow(view, attach, blocks);
  if (view.tracked === true && !accepts) return null;
  const grew = made.some((c) => c.c === "rows" && c.change === "added" && c.like === undefined);
  if (!grew && !accepts) return null;
  const line = head?.base?.block.kind === "table" ? head : undefined;
  const shown = line?.base?.line;
  const was = shown?.kind === "fixed" ? (readLook(shown.meta ?? [], true).look?.words ?? []) : [];
  if ([KEPT, LAST, ALL].some((w) => line?.look?.words.includes(w) === true && !was.includes(w)))
    return null;
  const at = base.findIndex((b) => b.anchor === own.anchor);
  const keeps =
    was.includes(ALL) ||
    (was.includes(KEPT) && at < base.length - 1) ||
    (was.includes(LAST) && at === base.length - 2);
  if (keeps || !sameParagraphs(run)) return null;
  // A cell's paragraphs, not a table its cell holds.
  const ops = (own.cells ?? []).flat().flatMap((anchor): SetParagraph[] =>
    textAt(view, anchor) === null
      ? []
      : [{ op: "set_paragraph", anchor, keepWithNext: true, rule: true }],
  );
  return ops.length === 0 ? null : { table: run.table, blocks, ops, row: null };
}
