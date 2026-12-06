// presentation.xml's slide list: a new p:sldId, one above the largest id in use, at least 256 and under 2^31, else
// the lowest free one (ECMA-376's range, from memory), placed after a slide or first; a slide's entry moved after
// another or first. Each entry keeps its own text when it moves, so its attributes stay as written.
import type { SlideKey } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { insertFirst, prefixed } from "../../deck-refs/xml-edits.ts";
import type { DeckModel } from "../../pml/index.ts";
import { attr, int, kid, kids, P, R } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";

const FIRST = 256;
const LIMIT = 2 ** 31;

export function newSlideId(deck: DeckModel): SlideKey {
  const used = new Set<number>(deck.slides.map((s) => s.key));
  const top = Math.max(FIRST - 1, ...used);
  if (top + 1 < LIMIT) return (top + 1) as SlideKey;
  for (let id = FIRST; id < LIMIT; id++) if (!used.has(id)) return id as SlideKey;
  throw new RangeError("every slide id is in use");
}

function slideList(t: XmlTokens): number {
  const list = kid(t, t.root, "sldIdLst", P);
  if (list === undefined) throw new RangeError("presentation.xml has no p:sldIdLst");
  return list;
}

function entryOf(t: XmlTokens, list: number, key: SlideKey): number | undefined {
  return kids(t, list, "sldId", P).find((e) => int(attr(t, e, "id")) === key);
}

/** Where an entry goes: right after `after`'s entry, or first in the list. */
function placeAt(t: XmlTokens, list: number, after: SlideKey | null, xml: string): XmlSplice {
  const prev = after === null ? undefined : entryOf(t, list, after);
  if (prev === undefined) return insertFirst(t, list, xml);
  const at = elementRange(t, prev).to;
  return { from: at, to: at, text: xml };
}

/** A new slide's entry, naming its relationship, after `after` or first. */
export function insertSlideEntry(
  t: XmlTokens,
  after: SlideKey | null,
  id: SlideKey,
  rel: string,
): XmlSplice {
  const list = slideList(t);
  const r = prefixFor(t, R) ?? "r";
  return placeAt(t, list, after, `<${prefixed(t, list, "sldId")} id="${id}" ${r}:id="${rel}"/>`);
}

/** A slide's entry cut from its place and written again after `after`, or first. */
export function moveSlideEntry(t: XmlTokens, key: SlideKey, after: SlideKey | null): XmlSplice[] {
  const list = slideList(t);
  const own = entryOf(t, list, key);
  if (own === undefined) throw new RangeError(`slide ${key} has no entry in p:sldIdLst`);
  const range = elementRange(t, own);
  const xml = t.source.slice(range.from, range.to);
  return [{ ...range, text: "" }, placeAt(t, list, after, xml)];
}

/** A slide's entry, to remove. */
export function slideEntry(t: XmlTokens, key: SlideKey): number | undefined {
  return entryOf(t, slideList(t), key);
}
