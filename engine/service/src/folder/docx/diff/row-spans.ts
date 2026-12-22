// A row line's cells merged across columns, ⟨merged⟩ in each place the cell before it covers: a ⟨merged⟩ typed anew
// widens the cell before it over that place, whose cell goes with its words, and words or nothing typed where one stood
// gives the place a cell of its own again. One set_table of the row's cells that so change (core/ops/table-spans.ts),
// which goes after the save's text. A merge down a column stays whole: a cell in one is no part of a merge across.
import type { RowBlock } from "@agentic-office/contracts";
import type { AnchorId, CellSet, PartedCell } from "@agentic-office/types";
import { shownGrid } from "../render/lines.ts";
import type { BaseEntry, BaseView } from "./base.ts";
import type { Makes } from "./copies.ts";
import type { RowLine } from "./line.ts";
import { newPlace } from "./new-cells.ts";
import type { Refusal } from "./problems.ts";
import type { Entry, Seq } from "./seq.ts";

const refusal = (said: string): { readonly refused: Refusal } => ({
  refused: { code: "not_expressible", capability: "table_structure", said },
});

/** Whether place `k` of a line is a cell's first: the cell before it covers no such place. */
export const starts = (r: RowLine, k: number): boolean => (r.cells[k] ?? []).length > 0 || r.above?.[k] === true;

/** Whether the line merges cells across columns, or parts them, where its base line does not. */
export const spansChange = (was: RowLine, now: RowLine): boolean =>
  was.cells.length === now.cells.length && was.cells.some((_, k) => starts(was, k) !== starts(now, k));

/** The end, from 0, of the columns the cell at place `k` covers: the next place that starts a cell. */
export const endOf = (r: RowLine, k: number): number => {
  const next = r.cells.findIndex((_, j) => j > k && starts(r, j));
  return next < 0 ? r.cells.length : next;
};

/** The cells of a row whose columns its line changes, or why a save cannot. `down`: whether a merge down holds a place. */
function spanAsks(
  block: RowBlock,
  was: RowLine,
  now: RowLine,
  down: (k: number) => boolean,
  copies: Makes,
): readonly CellSet[] | { readonly refused: Refusal } {
  const first = now.cells.findIndex((_, k) => !starts(now, k));
  if (first === 0)
    return refusal("The row's first cell has no cell before it to merge into: write ⟨merged⟩ in the cells after it.");
  const grid = new Map(shownGrid(block).map((g) => [g.column - 1, g.anchor]));
  const out: CellSet[] = [];
  for (const k of was.cells.keys()) {
    if (!starts(was, k)) continue;
    const anchor = grid.get(k) as AnchorId;
    if (!starts(now, k)) continue;
    const [had, has] = [endOf(was, k), endOf(now, k)];
    if (had === has) continue;
    const touched = was.cells.flatMap((_, j) => (j >= k && j < Math.max(had, has) ? [j] : []));
    const held = touched.find((j) => down(j));
    if (held !== undefined)
      return refusal(
        `Cell ${held + 1} of this row is in a merge down its column, which a merge across columns would cut: part those cells first, | | for ⟨merged above⟩, and merge across in the next save.`,
      );
    if (has > had) {
      if (has < was.cells.length && !starts(was, has))
        return refusal(
          `The merge ends inside a merged cell: write ⟨merged⟩ up to cell ${endOf(was, has)} too, or part that cell first.`,
        );
      out.push({ anchor, span: has - k });
      continue;
    }
    const then: PartedCell[] = [];
    for (let j = has; j < had; j++) {
      if (!starts(now, j) || endOf(now, j) !== j + 1)
        return refusal(
          "A merged cell is parted into cells of one column each: write each of them, | | for an empty one, and merge them again in the next save.",
        );
      const made = newPlace(now.cells[j] ?? [], copies, "A merged cell's part");
      if ("refused" in made) return { refused: made.refused };
      if (made.fields !== undefined)
        return refusal(
          `A cell parted from a merged one goes in without ${made.fields.join(" and ")}: write cell ${j + 1} without it, save, and copy it there in the next save.`,
        );
      const fill = now.fills?.[j] ?? null;
      then.push({
        text: made.text,
        ...(made.marks.length === 0 ? {} : { marks: made.marks }),
        ...(fill === null ? {} : { fill }),
      });
    }
    out.push({ anchor, span: has - k, then });
  }
  // A place whose cell goes to one that is itself new, or that no cell of the row covers whole.
  const cut = was.cells.some((_, k) => {
    if (!starts(was, k) || starts(now, k)) return false;
    const over = now.cells.findLastIndex((_, j) => j < k && starts(now, j));
    return over < 0 || !starts(was, over);
  });
  return cut
    ? refusal("This row's merges move from one cell to another: part the merged cells in one save and merge the others in the next.")
    : out;
}

/**
 * The cells of a paired row whose merges across columns its line changes, or why they stay. `rows`: its table's rows in
 * the base; null where the save changes the table's columns.
 */
export function across(e: Entry, rows: readonly BaseEntry[] | null, copies: Makes): ReturnType<typeof spanAsks> {
  const block = e.base?.block;
  if (block?.kind !== "row") return [];
  if (rows === null)
    return refusal(
      "Cells are merged across columns in a save of their own where the table's columns change: save the columns first.",
    );
  const below = rows[rows.findIndex((r) => r.anchor === block.anchor) + 1]?.line as RowLine | undefined;
  const [was, now] = [e.base?.line as RowLine, e.line as RowLine];
  const down = (k: number): boolean => [was, now, below].some((r) => r?.above?.[k] === true);
  return spanAsks(block, was, now, down, copies);
}

/** Whether every paragraph of the row's cells is words alone: no object, comment or pending change, nor a line under it. */
function wordsAlone(view: BaseView, seq: Seq, e: Entry): boolean {
  const b = e.base;
  const atoms = [b?.line, e.line].some((l) => l?.kind === "row" && l.cells.flat(2).some((t) => t.t === "atom"));
  if (b === null || atoms || seq.attach.some((a) => a.owner === b.anchor)) return false;
  return (b.cells ?? []).flat().every((a) => {
    const block = view.base.blocks.get(a)?.block;
    return block !== undefined && "text" in block && block.pending.length + block.comments.length === 0;
  });
}

/**
 * Tracked, a row whose line merges cells is struck and written again merged, a new row like it above its old one: beside
 * cells struck in it, the merged cell would run the row past the table's edge until the change is accepted. A row that
 * holds more than words, or stands in a merge down a column, keeps its place, and its cells change in it.
 */
export function remakeMerged(view: BaseView, seq: Seq): void {
  if (view.tracked !== true) return;
  for (const e of seq.entries) {
    const b = e.base;
    if (b === null || e.refused || e.line.kind !== "row" || e.line.nested === true) continue;
    const [was, now] = [b.line as RowLine, e.line];
    if (!spansChange(was, now) || !starts(now, 0)) continue;
    if (now.cells.some((_, k) => starts(now, k) && !starts(was, k))) continue;
    const below = view.groups.get(seq.group)?.[b.order + 1]?.line;
    const down = [was, now, below].some((r) => r?.kind === "row" && r.above?.includes(true) === true);
    if (down || !wordsAlone(view, seq, e)) continue;
    e.base = null;
    e.moved = true;
    e.remade = true;
    e.from = b;
    seq.movedAway.add(b.anchor);
  }
}
