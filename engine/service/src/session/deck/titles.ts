// A deck's draft as the turn's save writes it: docProps/app.xml's TitlesOfParts takes the title now of each slide
// the turn retitled, so the words a person replaced leave the package. Only at the save, never at a write, so
// doc.revert stays exact.
import { retitledParts } from "../../core/deck-refs/app-props.ts";
import { replaceParts } from "../../core/opc/index.ts";
import type { DeckDraft, DeckView } from "./types.ts";

/** The draft with its retitled slides' TitlesOfParts entries written, or null when it retitled none. */
export function withRetitledParts(view: DeckView): DeckDraft | null {
  const edit = retitledParts(view.state.doc, view.base.deck, view.state.deck);
  if (edit === null) return null;
  const r = replaceParts(view.state.doc, [edit]);
  return r.ok ? { ...view.state, doc: r.doc } : null;
}
