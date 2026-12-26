// Slides taken off a deck's list that its file still holds, words, notes and all: python-pptx has no call to take a
// slide out, and a script that strikes it from the list alone leaves its part behind. PowerPoint shows none of it, and
// whoever gets the file can read it. So does one that takes it out whole where a link of another slide leads to it. Said
// of slides the deck had, by their words, and not of one that came so.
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

interface Left {
  readonly part: PartName;
  /** The numbers of the slides that lead to it. */
  readonly from: readonly number[];
  /** Whether the presentation still leads to it too. */
  readonly held: boolean;
}
/** The slides' parts that the presentation or a slide of its list leads to and the list does not name. */
function unlisted({ doc, deck }: DeckRead): Left[] {
  const listed = new Set(deck.slides.map((s) => s.part.toLowerCase()));
  const ledTo = (from: PartName): PartName[] => relationshipsOf(doc, from).flatMap(({ part, type }) => (part !== null && type.endsWith("/slide") && !listed.has(part.toLowerCase()) ? [part] : []));
  const links = deck.slides.flatMap((s, i) => ledTo(s.part).map((part) => ({ part, from: i + 1 })));
  const held = new Set(ledTo(deck.part));
  return [...new Set([...held, ...links.map((l) => l.part)])].map((part) => ({ part, held: held.has(part), from: [...new Set(links.flatMap((l) => (l.part === part ? [l.from] : [])))] }));
}

export function slidesLeft({ was, now }: DeckLook): Finding[] {
  const left = unlisted(now);
  if (was === null || left.length === 0 || unlisted(was).length > 0) return [];
  const words = new Set(left.map((l) => wordsIn(now, l.part)).filter((w) => w !== ""));
  const those = was.deck.slides.flatMap((s, i) => {
    const w = wordsIn(was, s.part);
    return words.has(w) ? [`slide ${i + 1} ${quoted(w.split("|").find((t) => t.trim() !== "") ?? "")}`] : [];
  });
  if (those.length === 0) return [];
  const [is, it] = those.length === 1 ? ["is", "it"] : ["are", "them"];
  const from = [...new Set(left.flatMap((l) => l.from))].toSorted((a, b) => a - b);
  const linked = from.length === 0 ? "" : `, where a link on ${some(from.map((n) => `slide ${n}`))} still leads to ${it}`;
  const off = "ake out the parts too (python-pptx: `prs.part.drop_rel(rId)` for each relationship of `prs.part.rels` that leads to a slide and whose id no entry of `prs.slides._sldIdLst` has, then save)";
  // The file keeps what a link leads to, whatever the presentation lets go.
  const link = "Take that link off, or lead it to a slide of the deck (python-pptx: `shape.click_action.target_slide`, None for no link)";
  return [
    {
      key: "slides left",
      at: "the file",
      seen: `${some(those)} of the old deck ${is} off the list of slides and still in the file${linked}: PowerPoint does not show ${it}, but anybody who gets the file can read ${it} with a simple program`,
      fix: from.length === 0 ? `T${off}` : left.some((l) => l.held) ? `${link}, and t${off}` : link,
      rank: 2,
    },
  ];
}
