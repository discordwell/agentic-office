// A deck held open (../open.ts): its folder laid out and its lines, which reading it and changing it both begin with.
import { giveWay } from "@agentic-office/contracts/turns";
import { laidAsFiled, type FiledLayout } from "@agentic-office/deck/laid-out";
import { DEFAULT_LIMITS, openPackage, packageParts } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { openFile, type OpenFile } from "../open.ts";
import type { Refusal } from "../types.ts";
import { linesOf, type Laid } from "./lines.ts";
import { masterLines } from "./masters.ts";
import { placeOf } from "./place.ts";
import type { DeckMasterLine } from "./types.ts";

/** A deck's folder as its file has it, and the lines of its slides. */
export interface LaidDeck {
  readonly layout: FiledLayout;
  readonly lines: readonly Laid[];
  /** What stands on many slides by their masters and layouts. */
  readonly masters: readonly DeckMasterLine[];
}
export interface DeckFile {
  readonly open: OpenFile;
  laid(): Promise<LaidDeck>;
}
export type OpenedDeck =
  | { readonly ok: true; readonly file: DeckFile }
  | { readonly ok: false; readonly refused: Refusal };

export function openedDeck(bytes: Uint8Array): OpenedDeck {
  const open = openFile(bytes);
  return open.held("deck opened", () => openedAnew(open));
}

function openedAnew(open: OpenFile): OpenedDeck {
  const refused = (code: string, said: string): OpenedDeck => ({ ok: false, refused: { edit: null, code, said } });
  const read = openPackage(open.bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!read.ok)
    return read.refusal.reason === "strict_presentation"
      ? refused("strict_not_served", "The deck is saved as Strict Open XML, which is not read here: saved as a plain .pptx, it is.")
      : refused("file_unreadable", `The deck does not read: ${read.refusal.detail}.`);
  const model = readDeck(read.doc);
  if (!model.ok) return refused("file_unreadable", `The deck does not read: ${model.refusal.detail}.`);
  for (const p of packageParts(read.doc)) open.weight += p.xml?.text.length ?? 0;
  const laid = (): Promise<LaidDeck> =>
    open.held("deck laid out", async () => {
      await giveWay();
      const layout = await laidAsFiled(placeOf(open).open());
      await giveWay();
      return { layout, lines: linesOf(layout), masters: masterLines(layout) };
    });
  return { ok: true, file: { open, laid } };
}
