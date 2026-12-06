// How doc.render reads a deck's slides: its anchors as the deck binds them, and its pieces' boxes and core/fit's
// measure read against the drawn slides (render/deck.ts).
import { readDeckPages } from "../../render/deck.ts";
import type { FormatLook } from "../render.ts";
import { deckAnchor, deckLayout } from "./layout.ts";
import type { DeckParts } from "./types.ts";

export const DECK_LOOK: FormatLook<DeckParts> = {
  unit: "slide",
  anchor: (doc, text) => deckAnchor(doc.state, text),
  read: (doc, pages, deps) => readDeckPages(pages, deckLayout(doc.state, deps.fonts)),
};
