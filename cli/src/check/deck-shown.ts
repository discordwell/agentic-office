// The finders of a deck's check whose faults a look at the slides says beside their drawings too, so that they are put
// right before the check. They read the file alone and take no drawing.
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import type { DeckRead } from "@agentic-office/service/ao/check";
import type { Limit } from "../limit.ts";
import { chapterInside } from "./deck-chapter-inside.ts";
import { outOfSections } from "./deck-out-of-sections.ts";
import { picturesMet } from "./deck-pictures-met.ts";
import { sectionsAstray } from "./deck-sections-astray.ts";
import { shrunkStill } from "./deck-shrunk-still.ts";
import { smallWords } from "./deck-small-words.ts";
import { standIns } from "./deck-stand-ins.ts";
import { tableHeads } from "./deck-table-heads.ts";
import { tableTurns } from "./deck-table-turns.ts";
import { unseenWords } from "./deck-unseen.ts";
import { wordsBeside } from "./deck-words-beside.ts";
import { wordsCrossed } from "./deck-words-crossed.ts";
import { type Finder, findingLines } from "@agentic-office/service/ao/found";
import { foundBy, type DeckLook } from "./parts.ts";

export const SHOWN: readonly Finder<DeckLook>[] = [unseenWords, wordsCrossed, wordsBeside, smallWords, shrunkStill, tableHeads, tableTurns, standIns, outOfSections, chapterInside, sectionsAstray, picturesMet];

/** The deck, or why it does not read, as modelOf says it of a workbook. */
export function readOf(bytes: Uint8Array): DeckRead | string {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return `${opened.refusal.reason}: ${opened.refusal.detail}`;
  const read = readDeck(opened.doc);
  return read.ok ? { doc: opened.doc, deck: read.model } : `${read.refusal.reason}: ${read.refusal.detail}`;
}

/** What they say of a deck, a line each as the check has it. `old`: the deck as it was, null where none is known. */
export async function shownWrong(old: Uint8Array | null, bytes: Uint8Array, env: NodeJS.ProcessEnv, limit: Limit): Promise<string[]> {
  const now = old !== null && Buffer.from(old).equals(bytes) ? "as it was" : readOf(bytes);
  if (typeof now === "string") return [];
  const was = old === null ? null : readOf(old);
  return findingLines(await foundBy(SHOWN, { was: typeof was === "string" ? null : was, now, bytes: { was: old, now: bytes }, env, limit, toFill: false, laid: () => Promise.resolve(null) }));
}
