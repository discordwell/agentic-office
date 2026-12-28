// core/sheet-ops/tabs: renaming, moving and deleting sheets over every reference holder of core/refs. A whole save
// runs tabSteps in phase 6 beside the add, hide and unhide of sheets.ts, and one settle with tabSteps' seeds
// (session/sheet/phases.ts); applyTabOps is a batch of these operations alone.
export { applyTabOps, tabSteps, type TabPhase } from "./apply.ts";
export { deleteStep } from "./delete.ts";
export { moveStep } from "./move.ts";
export { renameStep } from "./rename.ts";
export type { TabEditOp } from "./step.ts";
