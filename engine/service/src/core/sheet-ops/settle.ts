// Phase 7 of a batch: recalculation of what the batch reached, through core/calc's recalculate and the Calculator seam,
// then the calculation chain, then the draft read again. What the engine wrote is kept beside it, so the effect
// guard can hold each written value to the engine's.
import type {
  CalcOutcome,
  Calculator,
  CellValue,
  RecalcFacts,
  RefusalReason,
} from "@agentic-office/contracts";
import type { CellAt, PartName } from "@agentic-office/types";
import { addressOf, keyOf, recalculate } from "../calc/index.ts";
import { asCellValue } from "../calc/cells.ts";
import { replaceParts, withoutParts, type PartEdit } from "../opc/index.ts";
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

/** The calculator, with the last outcome it gave kept. */
function recording(c: Calculator): { readonly calculator: Calculator; last(): CalcOutcome | null } {
  let seen: CalcOutcome | null = null;
  return {
    calculator: {
      engine: c.engine,
      async evaluate(pkg, deadlineMs) {
        seen = await c.evaluate(pkg, deadlineMs);
        return seen;
      },
    },
    last: () => seen,
  };
}

/** Each recalculated cell's value as the engine gave it, or null where the batch left it with no value. */
function engineWrites(
  after: SheetDraft,
  cells: readonly CellAt[],
  facts: RecalcFacts,
  outcome: CalcOutcome | null,
): EngineWrites {
  const out = new Map<string, CellValue | null>();
  if (outcome === null || !outcome.ok || !facts.ran) {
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

/** `rewritten`: every formula a shift rewrote, which core/refs' line operations pass. */
export async function settle(
  ctx: SheetOpsContext,
  before: SheetDraft,
  after: SheetDraft,
  writes: readonly CellWrite[],
  rewritten: readonly CellAt[] = [],
): Promise<Settled | RefusalReason> {
  const rec = recording(ctx.calculator);
  const recalc = await recalculate({
    doc: after.doc,
    model: after.model,
    set: writes.filter((w) => w.content !== undefined).map((w) => w.at),
    rewritten,
    trustAt: ctx.trustAt,
    baseFlag: ctx.baseFlag,
    calculator: rec.calculator,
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
  return {
    next: { doc, model: read.model },
    edits,
    removed,
    recalculated: recalc.recalculated,
    engine: engineWrites(after, recalc.recalculated, recalc.facts, rec.last()),
    facts: recalc.facts,
    chainDropped: drop !== null,
  };
}
