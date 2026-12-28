// sort_rows: the rows of a block put in the order its columns say. Each row goes whole, its cells with their looks,
// notes and links, and its height; what its formulas read of it they read still. A formula elsewhere that names a cell
// of one of the rows stays as it is, as Excel leaves it, and is worked out again.
import type { RefusalReason, SheetEffect, StructureFact } from "@agentic-office/contracts";
import type { CellAt, PartName, SortRows, XfIndex } from "@agentic-office/types";
import { graphOf } from "../../calc/index.ts";
import { tokensOf } from "../../refs/sheet-xml.ts";
import { fault } from "../../refs/step.ts";
import { expandedCell, groupMembers, StyleWriter } from "../../sheet-write/index.ts";
import type { SheetModel, WorkbookModel } from "../../sml/index.ts";
import { spliceXml } from "../../xml/index.ts";
import { Laid } from "../laid.ts";
import type { SheetDraft } from "../types.ts";
import { besideEdits, sheetSplices } from "./beside.ts";
import { boxOf, cellsIn, stopped, type Box } from "./box.ts";
import { formulaPlan, movedFormula, placed, type FormulaPlan } from "./formulas.ts";
import { movedLook, stripesOf } from "./looks.ts";
import { rowsInOrder } from "./order.ts";
import { sortedRowsSplice } from "./rows.ts";

export interface SortMade {
  /** The workbook with the rows sorted. */
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  /** The formulas whose value can hang on the order of the rows. */
  readonly seeds: readonly CellAt[];
  readonly fact: Omit<StructureFact, "op">;
  /** What the guard holds the sorted rows to: each cell, height and note as the sort left it. */
  readonly declared: {
    readonly cells: readonly Omit<SheetEffect["cells"][number], "op">[];
    readonly layout: NonNullable<SheetEffect["layout"]>[number];
    readonly notes: NonNullable<SheetEffect["notes"]>;
  };
}

/** Each formula the rows share with others written out in its own cell, so that it can go with its row. */
function unshared(laid: Laid, box: Box): RefusalReason | null {
  const part = box.sheet.part;
  if (part === null) return fault("sort_rows: the sheet has no part");
  const keys = new Set(cellsIn(box).map((c) => `${c.at.row},${c.at.col}`));
  const members = groupMembers(box.sheet, keys);
  if (members.length === 0) return null;
  const { source } = tokensOf(laid.doc, part);
  const splices = members.map((m) => {
    const { start, end } = box.sheet.cells.srcOf(m);
    return { from: start, to: end, text: expandedCell(source.slice(start, end), m.formula?.stored ?? "") };
  });
  return laid.lay([{ part, text: spliceXml(source, splices) }], "sort_formulas");
}

/** Whether a row holds something beside the box, which the row's height serves too. */
const besideBox = (box: Box): boolean =>
  box.rows.some((row) =>
    box.sheet.cells.row(row).some((c) => c.input.kind !== "empty" && (c.at.col < box.left || c.at.col > box.right)),
  );

function written(book: SheetDraft, op: SortRows, box: Box, plan: FormulaPlan, order: readonly number[]): Laid | RefusalReason {
  const { sheet } = box;
  if (sheet.part === null) return fault("sort_rows: the sheet has no part");
  const laid = new Laid(book.doc);
  const alone = unshared(laid, box);
  if (alone !== null) return alone;
  const goes = new Map(order.map((row, k) => [row, box.top + k]));
  const to = (row: number): number => goes.get(row) ?? row;
  const from = (row: number): number => order[row - box.top] ?? row;
  const writer = new StyleWriter(book.doc, book.model);
  const { styles } = book.model;
  const stripes = new Map(
    Array.from({ length: box.right - box.left + 1 }, (_, k) => [box.left + k, stripesOf(box, box.left + k, styles)]),
  );
  const t = tokensOf(laid.doc, sheet.part);
  const rows = sortedRowsSplice(t, box, {
    from,
    stays: plan.stays,
    look: (row, col): XfIndex =>
      movedLook(box, col, { from: from(row), to: row }, { styles, writer, stripes: stripes.get(col) ?? null }),
    formula: (c) => movedFormula(c, box, plan, to),
    heights: !besideBox(box),
  });
  const text = spliceXml(t.source, [rows, ...sheetSplices(t, op, box, to)]);
  const looks = writer.edit();
  const failed = laid.lay(
    [{ part: sheet.part, text }, ...besideEdits(book, op, box, to), ...(looks === null ? [] : [looks])],
    "sort_rows",
  );
  return failed ?? laid;
}

/** The formulas whose value can hang on the order: those of a column that stayed, and those that read other rows. */
function seedsOf(model: WorkbookModel, box: Box, plan: FormulaPlan): CellAt[] {
  const graph = graphOf(model);
  const inside = (at: CellAt): boolean =>
    at.sheet === box.sheet.key && at.row >= box.top && at.row <= box.bottom && at.col >= box.left && at.col <= box.right;
  const out: CellAt[] = [];
  for (const s of model.sheets)
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) {
        if (c.formula === null) continue;
        const reads = graph
          .precedents(c.at)
          .filter((x) => x.sheet === box.sheet.key && x.top <= box.bottom && x.bottom >= box.top && x.left <= box.right && x.right >= box.left);
        const others = inside(c.at) ? reads.some((x) => x.top !== r || x.bottom !== r) : reads.length > 0;
        if (others || (inside(c.at) && (plan.stays(c.at.col) || placed(c, box)))) out.push(c.at);
      }
  return out;
}

const keyed = (cells: readonly { readonly row: number; readonly col: number; readonly text: string }[]) =>
  new Map(cells.map((n) => [`${n.row},${n.col}`, n]));

function declaredOf(was: SheetModel, now: SheetModel, box: Box): SortMade["declared"] {
  const sheet = now.key;
  const cells = box.rows.flatMap((row) =>
    Array.from({ length: box.right - box.left + 1 }, (_, k) => box.left + k).flatMap((col) => {
      const [a, b] = [was.cells.get(row, col), now.cells.get(row, col)];
      if (a === undefined && b === undefined) return [];
      return [{ at: { sheet, row, col }, input: b?.input ?? { kind: "empty" as const }, xf: b?.xf ?? (0 as XfIndex) }];
    }),
  );
  const heights = box.rows.flatMap((row) => {
    const height = now.rows.get(row)?.size ?? null;
    return height === null || height === (was.rows.get(row)?.size ?? null) ? [] : [{ row, height }];
  });
  const notesOf = (s: SheetModel) => keyed(s.notes.map((n) => ({ row: n.at.row, col: n.at.col, text: n.text })));
  const [before, after] = [notesOf(was), notesOf(now)];
  const notes = [...new Map([...before, ...after])].flatMap(([key, n]) => {
    const text = after.get(key)?.text ?? null;
    return text === (before.get(key)?.text ?? null) ? [] : [{ sheet, row: n.row, col: n.col, text }];
  });
  return { cells, layout: { sheet, widths: [], heights }, notes };
}

/** A list's rows from `top` on put in an order that is given: `order[k]` is the row that comes to `top + k`. */
export function reorderedRows(book: SheetDraft, sheet: SheetModel, top: number, order: readonly number[]): SheetDraft | RefusalReason {
  const bottom = top + order.length - 1;
  const table = sheet.tables.find((t) => t.range.top <= bottom && t.range.bottom >= top);
  const cols: SortRows["cols"] = table === undefined ? [sheet.used?.left ?? 1, sheet.used?.right ?? 1] : [table.range.left, table.range.right];
  const op: SortRows = { op: "sort_rows", sheet: sheet.key, rows: [top, bottom], cols, by: [] };
  const box = boxOf(book.model, op);
  if ("code" in box) return box;
  if (besideBox(box)) return stopped({ problem: "cells beside the table would stay where they are", expected: "the rows moved cell by cell" });
  const plan = formulaPlan(op, box);
  if ("problem" in plan) return stopped(plan);
  const laid = written(book, op, box, plan, order);
  if ("code" in laid) return laid;
  const model = laid.read("reordered rows reread");
  return "code" in model ? model : { doc: laid.doc, model };
}

/** The sort planned on the draft: its parts and what the rows hold after it; or why they are not sorted. */
export function sortedRows(book: SheetDraft, op: SortRows, index: number): SortMade | RefusalReason {
  const box = boxOf(book.model, op);
  if ("code" in box) return box;
  const plan = formulaPlan(op, box);
  if ("problem" in plan) return stopped(plan);
  const order = rowsInOrder(box, op.by);
  if (order.every((row, k) => row === box.top + k)) return { code: "no_change", index, why: "same_text" };
  const laid = written(book, op, box, plan, order);
  if ("code" in laid) return laid;
  const model = laid.read("sort_rows reread");
  if ("code" in model) return model;
  const now = model.sheets.find((s) => s.key === op.sheet);
  if (now === undefined) return fault("sort_rows: the sheet is not read");
  return {
    book: { doc: laid.doc, model },
    parts: [...laid.edits.keys()],
    seeds: seedsOf(model, box, plan),
    declared: declaredOf(box.sheet, now, box),
    fact: {
      what: `${box.sheet.name} rows ${box.top} to ${box.bottom} sorted`,
      moved: "no other cell moved",
      sorted: { sheet: op.sheet, first: box.top, cols: [box.left, box.right], from: order, running: plan.running },
      rewritten: { formulas: 0, names: 0, ranges: 0, tables: 0, keptParts: 0 },
      rewrites: [],
      widened: [],
      removed: [],
      facts: [],
    },
  };
}
