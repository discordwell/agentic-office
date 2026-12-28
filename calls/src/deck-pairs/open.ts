// A deck's bytes opened and held open, or why they are not.
import type { PackageRefusal } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, packageParts } from "@agentic-office/service/core";
import { sideOf, type DeckSide } from "@agentic-office/service/core/deck-compare";
import { heldNow, openFile, type OpenFile } from "../open.ts";
import type { Refusal } from "../types.ts";

/** A deck held open. */
export interface DeckFile {
  readonly open: OpenFile;
  readonly side: DeckSide;
}
export type DeckOpened = { readonly ok: true; readonly file: DeckFile } | { readonly ok: false; readonly refused: Refusal };

/** Why a deck is not read, a slide show, a template and one with macros among them. */
const refusalOf = ({ reason, detail }: PackageRefusal): Refusal =>
  reason === "strict_presentation"
    ? { edit: null, code: "strict_not_served", said: "The deck is saved as Strict Open XML, which is not read here: saved as a plain .pptx, it is." }
    : { edit: null, code: "file_unreadable", said: `The deck does not read: ${detail}.` };

/** `name`: what the caller calls the file, which a refusal names where a call takes several. */
export function openedDeck(bytes: Uint8Array, name?: string): DeckOpened {
  const open = openFile(bytes);
  const opened = open.held("deck file", (): DeckOpened => {
    const beside = heldNow<DeckOpened>("deck file").flatMap((d) => (d.ok ? [d.file.side] : []));
    const read = sideOf(open.bytes, DEFAULT_LIMITS, beside.slice(0, 3));
    if (!read.ok) return { ok: false, refused: refusalOf(read.refusal) };
    for (const p of packageParts(read.side.doc)) open.weight += p.xml?.text.length ?? 0;
    return { ok: true, file: { open, side: read.side } };
  });
  if (opened.ok || name === undefined) return opened;
  return { ok: false, refused: { ...opened.refused, said: `\`${name}\`: ${opened.refused.said}` } };
}
