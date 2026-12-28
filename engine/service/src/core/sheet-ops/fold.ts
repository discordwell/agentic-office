// Formulas whose answer fills several cells, before a batch that works in those cells. Excel holds such an answer in the
// formula's one cell and lays it out anew each time, so a row goes in through it, its first cell is written over, and a
// value in another of its cells stands in its way. So a batch begins with each such formula folded into its first cell,
// the others empty, and the recalculation lays it out again where it finds room. A formula entered over just its own
// cells is one thing: it is written over or taken out whole, and refused in part, as Excel refuses it.
import type { Area, CellAt, SheetKey, SheetOp } from "@agentic-office/types";
import { membersOf, valueEdits } from "../calc/index.ts";
import { formulaCells } from "../calc/cells.ts";
import { replaceParts } from "../opc/index.ts";
import { readWorkbook, type CellModel } from "../sml/index.ts";
import type { SheetDraft } from "./types.ts";

export interface Folded {
  readonly book: SheetDraft;
  /** The formulas that are laid out again, at their cells in the draft. */
  readonly anchors: readonly CellAt[];
  /** Every cell an answer lay over. */
  readonly cells: readonly CellAt[];
}

interface Work {
  /** The cells the batch writes or empties. */
  readonly written: Area[];
  /** What a line operation or a sort takes hold of: it may cut through. */
  readonly cut: Area[];
}

const ALL = Number.MAX_SAFE_INTEGER;
const meets = (a: Area, b: Area): boolean => a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;

/** The areas of each sheet that the batch works in. */
function workOf(ops: readonly SheetOp[]): Map<SheetKey, Work> {
  const out = new Map<SheetKey, Work>();
  const on = (sheet: SheetKey): Work => {
    const had = out.get(sheet) ?? { written: [], cut: [] };
    out.set(sheet, had);
    return had;
  };
  const lines = (axis: "rows" | "cols", first: number, last: number): Area =>
    axis === "rows" ? { top: first, bottom: last, left: 1, right: ALL } : { top: 1, bottom: ALL, left: first, right: last };
  for (const op of ops) {
    if (op.op === "set_cells") for (const i of op.items) on(i.at.sheet).written.push(i.at);
    else if (op.op === "fill") for (const f of op.fills) on(f.range.sheet).written.push(f.range);
    else if (op.op === "insert") on(op.sheet).cut.push(lines(op.axis, op.before, op.before));
    else if (op.op === "delete") for (const s of op.spans) on(op.sheet).cut.push(lines(op.axis, s.first, s.last));
    else if (op.op === "sort_rows") on(op.sheet).cut.push({ top: op.rows[0], bottom: op.rows[1], left: op.cols[0], right: op.cols[1] });
  }
  return out;
}

const filledBy = (areas: readonly Area[], c: CellAt): boolean => areas.some((a) => a.top <= c.row && c.row <= a.bottom && a.left <= c.col && c.col <= a.right);

/** The draft with those formulas folded that the batch works in; null where it works in none. */
export function folded(draft: SheetDraft, ops: readonly SheetOp[]): Folded | string | null {
  const work = workOf(ops);
  if (work.size === 0) return null;
  const { model } = draft;
  const [anchors, gone]: [CellModel[], CellModel[]] = [[], []];
  for (const c of formulaCells(model)) {
    const [spill, w] = [c.formula?.spill ?? null, work.get(c.at.sheet)];
    if (spill === null || w === undefined || (spill.top === spill.bottom && spill.left === spill.right)) continue;
    const members = [c, ...membersOf(model, c)];
    if (c.formula?.storage === "dynamic_array") {
      if ([...w.written, ...w.cut].some((a) => meets(a, spill))) anchors.push(c);
    } else if (c.formula?.storage === "array" && members.every((m) => filledBy(w.written, m.at))) gone.push(c);
  }
  if (anchors.length + gone.length === 0) return null;
  const all = (c: CellModel): CellModel[] => [c, ...membersOf(model, c)];
  const cell = (at: CellAt): Area => ({ top: at.row, bottom: at.row, left: at.col, right: at.col });
  const writes = [
    ...anchors.flatMap((c) => all(c).map((m) => (m === c ? { cell: c, value: c.cached, over: cell(c.at) } : { cell: m, value: null }))),
    // Its cells stand as they are, each by itself, for what is written over them.
    ...gone.map((c) => ({ cell: c, value: c.cached, over: null })),
  ];
  const written = replaceParts(draft.doc, valueEdits(draft.doc, model, writes));
  if (!written.ok) return written.refusal.detail;
  const read = readWorkbook(written.doc);
  if (!read.ok) return read.refusal.detail;
  return { book: { doc: written.doc, model: read.model }, anchors: anchors.map((c) => c.at), cells: [...anchors, ...gone].flatMap((c) => all(c).map((m) => m.at)) };
}
