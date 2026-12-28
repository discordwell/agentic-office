// make, a new deck: with the masters, layouts, size and colours of another one and none of its slides, or plain, with one
// empty title slide.
import { authored, DEFAULT_LIMITS, openPackage, pptxLike, pptxStarter, savePackage } from "@agentic-office/service/core";
import type { Refused } from "../types.ts";
import type { DeckNew, MadeBase } from "./types.ts";

export function deckNew({ like, author, now = new Date() }: DeckNew): MadeBase | Refused {
  const made = like === undefined ? { bytes: pptxStarter() } : pptxLike(like, true);
  if ("reason" in made) {
    const said = made.reason === "encrypted" ? "The deck in `like` is encrypted: only its password opens it." : `The file in \`like\` gives no look: ${made.detail}.`;
    return { ok: false, refused: [{ edit: null, code: made.reason === "encrypted" ? "encrypted" : "look_unreadable", said }] };
  }
  const opened = openPackage(made.bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(`the new deck does not open: ${opened.refusal.detail}`);
  return { ok: true, format: "deck", file: savePackage(authored(opened.doc, author ?? null, now)), notes: [] };
}
