// presentation.xml's slide list: a new p:sldId, one above the largest id in use, at least 256 and under 2^31, else
// the lowest free one (ECMA-376's range, from memory), placed after a slide or first; a slide's entry moved after
// another or first. Each entry keeps its own text when it moves, so its attributes stay as written, but for an id that
// two entries share: whatever changes the list gives each the one it is known by (pml/presentation.ts).
import type { SlideKey } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { insertFirst, prefixed, setAttribute } from "../../deck-refs/xml-edits.ts";
import type { DeckModel } from "../../pml/index.ts";
import { slideEntries, unusedSlideId } from "../../pml/presentation.ts";
import { kid, P, R } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";

export const newSlideId = (deck: DeckModel): SlideKey => unusedSlideId(new Set<number>(deck.slides.map((s) => s.key)));

/** Every entry's id written as the slide is known, where it is not; `but`: an entry that goes. */
export const idSplices = (t: XmlTokens, but?: number): XmlSplice[] =>
  slideEntries(t).flatMap(({ el, id, key }) => (id === key || el === but ? [] : [setAttribute(t, el, "id", String(key))]));

function slideList(t: XmlTokens): number {
  const list = kid(t, t.root, "sldIdLst", P);
  if (list === undefined) throw new RangeError("presentation.xml has no p:sldIdLst");
  return list;
}

const entryOf = (t: XmlTokens, key: SlideKey): number | undefined => slideEntries(t).find((e) => e.key === key)?.el;

/** Where an entry goes: right after `after`'s entry, or first in the list. */
function placeAt(t: XmlTokens, list: number, after: SlideKey | null, xml: string): XmlSplice {
  const prev = after === null ? undefined : entryOf(t, after);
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

/** A slide's entry cut from its place and written again after `after`, or first, each entry with its own id. */
export function moveSlideEntry(t: XmlTokens, key: SlideKey, after: SlideKey | null): XmlSplice[] {
  const list = slideList(t);
  const own = entryOf(t, key);
  if (own === undefined) throw new RangeError(`slide ${key} has no entry in p:sldIdLst`);
  const range = elementRange(t, own);
  const id = setAttribute(t, own, "id", String(key));
  const xml = `${t.source.slice(range.from, id.from)}${id.text}${t.source.slice(id.to, range.to)}`;
  return [{ ...range, text: "" }, placeAt(t, list, after, xml), ...idSplices(t, own)];
}

/** A slide's entry, to remove. */
export function slideEntry(t: XmlTokens, key: SlideKey): number | undefined {
  return entryOf(t, key);
}
