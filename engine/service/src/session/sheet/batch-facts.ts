// What one workbook batch did beside its next draft: each cell before and after, the line ops' cells, the departures
// it added and fixed, its structure facts and its layout facts, for the receipt, the history and the turn's cells.
import type { Rewrites } from "../../core/refs/holders.ts";
import type {
  RecalcFacts,
  SheetChartFact,
  SheetLayoutFact,
  SheetNoteFact,
  SheetReceiptNote,
  ShownCell,
  StructureFact,
} from "@agentic-office/contracts";
import type { CellAt, OpId, XfIndex } from "@agentic-office/types";
import { factsOf } from "../../core/refs/apply.ts";
import type { Between } from "../../core/refs/between.ts";
import type { Again } from "../../core/refs/one-formula.ts";
import type { Phase4, phase5 } from "../../core/refs/phases.ts";
import type { HolderChange } from "../../core/refs/types.ts";
import { later } from "../../core/later.ts";
import type { StyleTable } from "../../core/sml/index.ts";
import { addressAt, sheetOf, shownAt, type CellWrite } from "../../core/sheet-ops/context.ts";
import { departureChanges } from "../../core/sheet-ops/departures.ts";
import type { CellFact, SheetDraft } from "../../core/sheet-ops/index.ts";
import type { EdgeMoved } from "../../core/refs/row-frames.ts";
import { numberedAs } from "./classes.ts";

/** What one batch did, beside its next draft: what the receipt, the history and the turn's cells read. */
export interface BatchFacts {
  readonly notes: readonly SheetReceiptNote[];
  readonly cells: readonly CellFact[];
  readonly recalc: RecalcFacts;
  readonly departures: { readonly added: readonly string[]; readonly fixed: readonly string[] };
  readonly structure: readonly StructureFact[];
  /** Each column of an insert's new rows between two formulas, filled or left empty, where the batch leaves it. */
  readonly between: readonly Between[];
  /** Cells the file had, right under new rows, that read past these, each with the formula that would not. */
  readonly past: readonly Again[];
  /** Each rows insert whose new rows take their looks from the data below them, by its op: that row. */
  readonly looksBelow: ReadonlyMap<OpId, number>;
  /** Each line at a list's edge that went from the row that was its last, or first, to the new one that is. */
  readonly edges: readonly EdgeMoved[];
  /** The batch's line changes in the order phase 4 ran them, on addresses of the draft before. */
  readonly changes: readonly HolderChange[];
  /** Formula cells whose span grew over inserted lines, where the batch leaves them. */
  readonly grown: readonly CellAt[];
  /** Every reference each line op rewrote, uncapped: the structure facts list only the first ones. */
  readonly rewrites: ReadonlyMap<OpId, Rewrites>;
  /** The widths and panes it changed. */
  readonly layout: readonly SheetLayoutFact[];
  readonly charts: readonly SheetChartFact[];
  readonly cellNotes: readonly SheetNoteFact[];
}
export type LinePhase = {
  readonly p4: Phase4;
  readonly p5: Extract<ReturnType<typeof phase5>, { made: unknown }>;
};
/** What the facts read of a batch's phases. */
interface Phases {
  readonly lines: LinePhase | null;
  readonly notes: readonly SheetReceiptNote[];
  readonly changes: readonly HolderChange[];
  readonly joins: { readonly structure: readonly StructureFact[] };
  readonly tabs: { readonly structure: readonly StructureFact[] };
  readonly charts: readonly SheetChartFact[];
  readonly cellNotes: readonly SheetNoteFact[];
  readonly classes: StyleTable;
}

/** A new line's cell before the batch: empty, in the class of xf 0. */
function unstyled(shown: ShownCell, next: SheetDraft): ShownCell {
  const id = next.model.styles.classOf(0 as XfIndex)?.id;
  return id === undefined ? shown : { ...shown, style: id };
}

export function factsOfBatch(
  draft: SheetDraft,
  next: SheetDraft,
  ph: Phases,
  cellsNow: readonly { readonly w: CellWrite; readonly at: CellAt }[],
  recalc: RecalcFacts,
  grown: readonly CellAt[],
  layout: readonly SheetLayoutFact[],
): BatchFacts {
  const cellFacts: CellFact[] = cellsNow.flatMap(({ w, at }) => {
    const before = sheetOf(draft.model, w.at.sheet);
    const after = sheetOf(next.model, at.sheet);
    if (before === undefined || after === undefined) return [];
    const now = shownAt(next.model, after, at);
    const fact: CellFact = {
      op: w.op,
      at: addressAt(next.model, at),
      before: shownAt(draft.model, before, w.at),
      after: now,
      style: now.style,
      how: w.how,
    };
    return [fact];
  });
  const lines = ph.lines;
  const p4 =
    lines === null
      ? null
      : { ...lines.p4.book, model: numberedAs(lines.p4.book.model, ph.classes) };
  const lineFacts =
    lines === null || p4 === null
      ? []
      : factsOf(p4, next, lines.p5.made, lines.p5.payload).map((f) => ({
          ...f,
          before: unstyled(f.before, next),
        }));
  const made =
    lines === null ? [] : [...lines.p5.made.map((m) => m.at), ...lines.p5.payload.map((w) => w.at)];
  // A batch with line items compares its departures with the draft after them, as the core's line operations do.
  const was = p4 === null ? draft.model : p4.model;
  const departures = later(() => departureChanges(was, next.model, [...cellsNow.map((c) => c.at), ...made]));
  return {
    notes: ph.notes,
    cells: [...cellFacts, ...lineFacts],
    recalc,
    get departures() {
      return departures();
    },
    structure: [
      ...(lines?.p4.done.map((d) => d.fact) ?? []),
      ...ph.joins.structure,
      ...ph.tabs.structure,
    ],
    between: lines?.p5.between ?? [],
    past: lines?.p5.past ?? [],
    looksBelow: lines?.p5.looksBelow ?? new Map(),
    edges: lines?.p5.edges ?? [],
    changes: ph.changes,
    grown,
    rewrites: new Map((lines?.p4.done ?? []).map((d) => [d.change.op, d.rw.rewrites])),
    layout,
    charts: ph.charts,
    cellNotes: ph.cellNotes,
  };
}
