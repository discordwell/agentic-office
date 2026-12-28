// core/deck-compare: two decks compared by what a reader sees of them, whoever wrote either.
export { sideOf, type DeckSide, type SideRead } from "./side.ts";
export { compareDecks, type DeckDiff } from "./deck.ts";
export { newsOf, type News } from "./news.ts";
export { deckSaid } from "./ground.ts";
export { actsOf, actsTogether, type Act, type ActKind, type Acts, type Place, type Unit } from "./acts.ts";
export { placeAcross } from "./across.ts";
export { piecesIn, type PieceAt } from "./pair-pieces.ts";
export { notesOf, type DeckNote } from "./notes.ts";
