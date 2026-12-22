// core/deck-ops/look: the deck's place, picture, look, match and theme ops, written through core/deck-write's
// bodies, part plan and effect guard.
export { applyDeckLook, type DeckLookOp, type DeckLookOutcome } from "./apply.ts";
export { fillCrop } from "../../deck-write/picture-file.ts";
export type { LookContext, LookImage } from "./work.ts";
