// Slides taken off a deck's list that its file still holds, words, notes and all: python-pptx has no call to take a
// slide out, and a script that strikes it from the list alone leaves its part behind. PowerPoint shows none of it, and
// whoever gets the file can read it. Said of slides the deck had, by their words, and not of one that came so.
import { some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { partXml, relationshipsOf } from "@agentic-office/service/core/opc";
import type { PartName } from "@agentic-office/types";
import type { DeckLook } from "./parts.ts";
import { quoted } from "./said-once.ts";

/** The words of a slide's part, run by run; "" where it has none. */
function wordsIn({ doc }: DeckRead, part: PartName): string {
  const x = partXml(doc, part);
  return x?.ok === true ? [...x.xml.text.matchAll(/<a:t(?: [^>]*)?>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "").join("|") : "";
}

/** The slides' parts that the presentation leads to and its list does not name. */
function unlisted({ doc, deck }: DeckRead): PartName[] {
  const listed = new Set(deck.slides.map((s) => s.part.toLowerCase()));
  return relationshipsOf(doc, deck.part).flatMap(({ part, type }) => (part !== null && type.endsWith("/slide") && !listed.has(part.toLowerCase()) ? [part] : []));
}

export function slidesLeft({ was, now }: DeckLook): Finding[] {
  const left = unlisted(now);
  if (was === null || left.length === 0 || unlisted(was).length > 0) return [];
  const words = new Set(left.map((part) => wordsIn(now, part)).filter((w) => w !== ""));
  const those = was.deck.slides.flatMap((s, i) => {
    const w = wordsIn(was, s.part);
    return words.has(w) ? [`slide ${i + 1} ${quoted(w.split("|").find((t) => t.trim() !== "") ?? "")}`] : [];
  });
  if (those.length === 0) return [];
  const [is, it] = those.length === 1 ? ["is", "it"] : ["are", "them"];
  return [
    {
      key: "slides left",
      at: "the file",
      seen: `${some(those)} of the old deck ${is} off the list of slides and still in the file: PowerPoint does not show ${it}, but anybody who gets the file can read ${it} with a simple program`,
      fix: "Take out the parts too (python-pptx: `prs.part.drop_rel(rId)` for each relationship of `prs.part.rels` that leads to a slide and whose id no entry of `prs.slides._sldIdLst` has, then save)",
      rank: 2,
    },
  ];
}
