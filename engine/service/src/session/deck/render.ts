// How doc.render reads a deck's slides: its anchors as the deck binds them, and its pieces' boxes and core/fit's
// measure read against the drawn slides (render/deck.ts). Every drawing of a draft, doc.render's and deck.render's, is
// of render/deck-copy.ts's copy.
import type { DeckState } from "../../core/pieces/index.ts";
import { savePackage } from "../../core/opc/index.ts";
import { readDeckPages } from "../../render/deck.ts";
import { drawnDeck } from "../../render/deck-copy.ts";
import type { FormatLook } from "../render.ts";
import { deckAnchor, deckLayout } from "./layout.ts";
import type { DeckParts } from "./types.ts";

/** The bytes a draft is drawn from. */
export const drawnBytes = (state: DeckState): Uint8Array =>
  savePackage(drawnDeck(state.doc, state.deck));

export const DECK_LOOK: FormatLook<DeckParts> = {
  unit: "slide",
  anchor: (doc, text) => deckAnchor(doc.state, text),
  read: (doc, pages, deps) => readDeckPages(pages, deckLayout(doc.state, deps.fonts)),
  drawn: drawnBytes,
  bare: (state) => state.deck.slides.length === 0,
};
