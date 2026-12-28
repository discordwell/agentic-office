// A deck as its check reads it.
import { DEFAULT_LIMITS, openPackage } from "../../core/index.ts";
import { readDeck } from "../../core/pml/index.ts";
import type { DeckRead } from "../check/index.ts";

/** The deck, or why it does not read, as modelOf says it of a workbook. */
export function readDeckOf(bytes: Uint8Array): DeckRead | string {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return `${opened.refusal.reason}: ${opened.refusal.detail}`;
  const read = readDeck(opened.doc);
  return read.ok ? { doc: opened.doc, deck: read.model } : `${read.refusal.reason}: ${read.refusal.detail}`;
}
