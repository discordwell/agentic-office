// make, a new deck: with the masters, layouts, size and colours of another one and none of its slides, or plain, with one
// empty title slide.
import { countried } from "@agentic-office/contracts/marks";
import { authored, DEFAULT_LIMITS, deckInLanguage, openPackage, pptxLike, pptxStarter, savePackage } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import type { Refused } from "../types.ts";
import { languageFault } from "./language.ts";
import type { DeckNew, MadeBase } from "./types.ts";

export function deckNew({ like, language, author, now = new Date() }: DeckNew): MadeBase | Refused {
  const unspoken = languageFault(language);
  if (unspoken !== null) return unspoken;
  const made = like === undefined ? { bytes: pptxStarter() } : pptxLike(like, true);
  if ("reason" in made) {
    const said = made.reason === "encrypted" ? "The deck in `like` is encrypted: only its password opens it." : `The file in \`like\` gives no look: ${made.detail}.`;
    return { ok: false, refused: [{ edit: null, code: made.reason === "encrypted" ? "encrypted" : "look_unreadable", said }] };
  }
  const opened = openPackage(made.bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(`the new deck does not open: ${opened.refusal.detail}`);
  const doc = authored(opened.doc, author ?? null, now);
  if (language === undefined) return { ok: true, format: "deck", file: savePackage(doc), notes: [] };
  const read = readDeck(doc);
  if (!read.ok) throw new Error(`the new deck does not read: ${read.refusal.detail}`);
  // PowerPoint knows a language with its country.
  const spoken = /^[a-z]{2,3}$/iu.test(language) ? countried(language) : language;
  return { ok: true, format: "deck", file: savePackage(deckInLanguage({ doc, deck: read.model }, spoken)), notes: [] };
}
