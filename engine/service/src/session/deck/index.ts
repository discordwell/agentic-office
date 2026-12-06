// The deck's session: the turn kernel over the deck FormatCore, alone or beside other formats' cores
// (session/mixed.ts). The subpath is @agentic-office/service/session/deck.
export { deckCore, DECK_WRITES, type DeckCore } from "./core.ts";
export type { DeckCreated } from "./create.ts";
export {
  DECK_BUDGET,
  type CallRenderer,
  type DeckFound,
  type DeckIconsRead,
  type DeckRead,
} from "./reads.ts";
export { deckDoors, openDeckSession, type DeckSession } from "./session.ts";
export type { DeckCall, DeckDraft, DeckParts, DeckTool, DeckView } from "./types.ts";
