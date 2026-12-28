// Phase 7 of a batch: recalculation of what the batch reached, through core/calc's recalculate and the Calculator seam,
// then the calculation chain, then the draft read again. What the engine wrote is kept beside it, so the effect
// guard can hold each written value to the engine's.
import type { CalcOutcome, CellValue, RecalcFacts, RefusalReason } from "@agentic-office/contracts";
import type { CellAt, PartName } from "@agentic-office/types";
import { addressOf, cellsWithout, keyOf, recalculate, type BatchInput } from "../calc/index.ts";
import { asCellValue, sheetOf } from "../calc/cells.ts";
import { packAhead, replaceParts, withoutParts, type PartEdit } from "../opc/index.ts";
import { readWorkbook } from "../sml/index.ts";
import { chainDrop, type EngineWrites } from "../sheet-write/index.ts";
import { placeOf, type CellWrite } from "./context.ts";
import type { SheetDraft, SheetOpsContext } from "./types.ts";

export interface Settled {
  readonly next: SheetDraft;
  readonly edits: readonly PartEdit[];
  readonly removed: readonly PartName[];
  readonly recalculated: readonly CellAt[];
  readonly engine: EngineWrites;
  readonly facts: RecalcFacts;
  readonly chainDropped: boolean;
}

const fault = (id: string): RefusalReason => ({
  code: "core_fault",
  guard: "post_write_check",
  id,
});

/** Each recalculated cell's value as the engine gave it, or null where the batch left it with no value. */
function engineWrites(
  after: SheetDraft,
  cells: readonly CellAt[],
  facts: RecalcFacts,
  outcome: CalcOutcome,
): EngineWrites {
  const out = new Map<string, CellValue | null>();
  if (!outcome.ok || !facts.ran) {
    for (const at of cells) out.set(keyOf(at), null);
    return out;
  }
  const blank = new Set(facts.notComputed.map((n) => n.at));
  const circular = new Set(outcome.circular);
  for (const at of cells) {
    const key = keyOf(at);
    const v = outcome.values.get(key);
    const none =
      v === undefined ||
      circular.has(key) ||
      outcome.unsupported.has(key) ||
      blank.has(addressOf(after.model, at));
    out.set(key, none ? null : asCellValue(v));
  }
  return out;
}

/** The formulas a batch reaches beside the cells it writes. */
export interface ReachedBeside {
  /** Every formula a shift rewrote, which core/refs' line operations pass. */
  readonly rewritten?: readonly CellAt[];
  /** Those that name a table or a column there was none of before the batch. */
  readonly named?: readonly CellAt[];
  /** Cells that a formula's answer lay over before the batch, which hold what the engine gives them now, or nothing. */
  readonly cleared?: readonly CellAt[];
  /** Where the batch moved lines or sheets: BatchInput.moved, on the draft it began from. */
  readonly moved?: Omit<NonNullable<BatchInput["moved"]>, "doc" | "model"> | null;
}

export async function settle(
  ctx: SheetOpsContext,
  before: SheetDraft,
  after: SheetDraft,
  writes: readonly CellWrite[],
  { rewritten = [], named = [], moved = null, cleared = [] }: ReachedBeside = {},
): Promise<Settled | RefusalReason> {
  // The engine works beside this thread: so does the packing of what is written by now.
  void packAhead(after.doc);
  const missing = ctx.worksOutMissing === true ? cellsWithout(after.model).map((c) => c.at) : [];
  const recalc = await recalculate({
    doc: after.doc,
    model: after.model,
    set: writes.filter((w) => w.content !== undefined).map((w) => w.at),
    untold: writes.flatMap((w) => (w.content?.kind === "formula" && w.content.spills === "maybe" ? [w.at] : [])),
    rewritten: [...rewritten, ...named, ...missing],
    named,
    ...(moved === null ? {} : { moved: { ...moved, doc: before.doc, model: before.model } }),
    trusted: ctx.trusted,
    baseFlag: ctx.baseFlag,
    calculator: ctx.calculator,
    ...(ctx.whose === undefined ? {} : { whose: ctx.whose }),
    deadlineMs: ctx.deadlineMs,
    today: ctx.today,
    placeOf: (at) => placeOf(after.model, at),
  });
  const valued = replaceParts(after.doc, recalc.edits);
  if (!valued.ok) return fault(`value_write: ${valued.refusal.reason}: ${valued.refusal.detail}`);
  let doc = valued.doc;
  const edits: PartEdit[] = [...recalc.edits];
  const drop = chainDrop(doc, before.model, after.model);
  const removed: PartName[] = [];
  if (drop !== null) {
    const r = replaceParts(doc, drop.edits);
    const gone = r.ok ? withoutParts(r.doc, [drop.part]) : r;
    if (!gone.ok) return fault(`chain_drop: ${gone.refusal.reason}: ${gone.refusal.detail}`);
    doc = gone.doc;
    edits.push(...drop.edits);
    removed.push(drop.part);
  }
  const read = readWorkbook(doc);
  if (!read.ok) return fault(`reread: ${read.refusal.reason}: ${read.refusal.detail}`);
  const own = new Set([...writes.filter((w) => w.content !== undefined).map((w) => w.at), ...recalc.recalculated].map(keyOf));
  const stands = (at: CellAt): boolean => sheetOf(after.model, at.sheet)?.cells.get(at.row, at.col)?.formula != null;
  const emptied = cleared.filter((at) => !own.has(keyOf(at)) && !stands(at));
  return {
    next: { doc, model: read.model },
    edits,
    removed,
    recalculated: [...recalc.recalculated, ...emptied],
    engine: new Map([...engineWrites(after, recalc.recalculated, recalc.facts, recalc.outcome), ...emptied.map((at) => [keyOf(at), null] as const)]),
    facts: recalc.facts,
    chainDropped: drop !== null,
  };
}
