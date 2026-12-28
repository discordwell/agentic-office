// A deck held open (../open.ts): its package and its model, and its folder laid out with its lines, which every call on it
// begins with.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import { giveWay } from "@agentic-office/contracts/turns";
import { laidAsFiled, type FiledLayout } from "@agentic-office/deck/laid-out";
import { DEFAULT_LIMITS, packageParts } from "@agentic-office/service/core";
import { sideOf, type DeckSide } from "@agentic-office/service/core/deck-compare";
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
  readonly side: DeckSide;
  laid(): Promise<LaidDeck>;
}
export type OpenedDeck =
  | { readonly ok: true; readonly file: DeckFile }
  | { readonly ok: false; readonly refused: Refusal };

const refusalOf = ({ reason, detail }: PackageRefusal): Refusal =>
  reason === "strict_presentation"
    ? { edit: null, code: "strict_not_served", said: "The deck is saved as Strict Open XML, which is not read here: saved as a plain .pptx, it is." }
    : { edit: null, code: "file_unreadable", said: `The deck does not read: ${detail}.` };

/**
 * `name`: what the caller calls the file, which a refusal names where a call takes several. `like`: another version of the
 * deck that is open, from which it takes what both hold; what it gives is the same.
 */
export function openedDeck(bytes: Uint8Array, { name, like }: { readonly name?: string; readonly like?: DeckFile | undefined } = {}): OpenedDeck {
  const open = openFile(bytes);
  const opened = open.held("deck opened", () => openedAnew(open, like?.side.doc));
  if (opened.ok || name === undefined) return opened;
  return { ok: false, refused: { ...opened.refused, said: `\`${name}\`: ${opened.refused.said}` } };
}

function openedAnew(open: OpenFile, like?: OpenDocument): OpenedDeck {
  const read = sideOf(open.bytes, DEFAULT_LIMITS, like);
  if (!read.ok) return { ok: false, refused: refusalOf(read.refusal) };
  for (const p of packageParts(read.side.doc)) open.weight += p.xml?.text.length ?? 0;
  const laid = (): Promise<LaidDeck> =>
    open.held("deck laid out", async () => {
      await giveWay();
      const layout = await laidAsFiled(placeOf(open).open());
      await giveWay();
      return { layout, lines: linesOf(layout), masters: masterLines(layout) };
    });
  return { ok: true, file: { open, side: read.side, laid } };
}
