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

const SAID: Partial<Record<PackageRefusal["reason"], readonly [string, string]>> = {
  encrypted: ["encrypted", "The file is encrypted: only its password opens it."],
  unsupported_main_part: ["format_not_served", "This is no deck (.pptx)."],
  binary_presentation: ["format_not_served", "This is a deck of the old form (.ppt): give one saved as .pptx."],
  strict_presentation: ["format_not_served", "This deck is saved as Strict Open XML: give one saved as a plain .pptx."],
};

/** `name`: what the caller calls the file, which a refusal names where a call takes several. */
export function openedDeck(bytes: Uint8Array, name?: string): DeckOpened {
  const open = openFile(bytes);
  const opened = open.held("deck file", (): DeckOpened => {
    const beside = heldNow<DeckOpened>("deck file").flatMap((d) => (d.ok ? [d.file.side] : []));
    const read = sideOf(open.bytes, DEFAULT_LIMITS, beside.slice(0, 3));
    if (!read.ok) {
      const { reason, detail } = read.refusal;
      const [code, said] = SAID[reason] ?? ["damaged", `No program opens this file whole: ${detail}.`];
      return { ok: false, refused: { edit: null, code, said } };
    }
    for (const p of packageParts(read.side.doc)) open.weight += p.xml?.text.length ?? 0;
    return { ok: true, file: { open, side: read.side } };
  });
  if (opened.ok || name === undefined) return opened;
  return { ok: false, refused: { ...opened.refused, said: `\`${name}\`: ${opened.refused.said}` } };
}
