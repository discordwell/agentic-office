// core/deck-write: the deck's text, bullet and span-format ops written as splices on the parts they touch, ids and
// part names, reference counts, notes slides, and the effect guard. The reference holders a piece delete or a
// paragraph move needs are in core/deck-refs.
export { applyDeckWrites, type DeckTextOp, type DeckWriteOutcome } from "./apply.ts";
export { crowdedChart } from "./chart-crowd.ts";
export { topShapeId, ShapeIds } from "./ids.ts";
export { PartPlan, reachable, relType, type Built, type RelTarget } from "./parts.ts";
export { SCALED } from "./drawing/add.ts";
export { WHOLE_WORDS } from "./table/said.ts";
export { verifyDeckEffect } from "./verify.ts";
export type { DeckWriteContext } from "./work.ts";
