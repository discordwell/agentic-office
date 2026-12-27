// A new slide that a change put into a deck twice, as a script leaves it that ran once more on what it had written: the two
// are the same in all they hold, notes too. A slide copied from one the deck had may be meant, and so may an empty one,
// and one that stands after each part, as an exercise or a pause does.
import { cut, slideName, slidesNow, slideWords, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { crc32, partBytes, partXml, relationshipsOf } from "@agentic-office/service/core/opc";
import type { SlideModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import type { DeckLook } from "./parts.ts";

/** Fewer words of a slide tell nothing. */
const WORDS = 5;

/** What each writing of a slide gives anew: the names and numbers of its shapes, and the ids PowerPoint knows them by. */
const ANEW = /<(?:p14|a16):creationId [^>]*>|(?<=<p:cNvPr )[^>]*?(?=\/?>)/gu;
const ALT = /\bdescr="[^"]*"/u;

/** What a slide or its notes show, whatever its parts are called; null where one of them cannot be read. */
function signOf(doc: DeckRead["doc"], part: PartName): string | null {
  const x = partXml(doc, part);
  if (x?.ok !== true) return null;
  let text = x.xml.text.replace(ANEW, (own) => ALT.exec(own)?.[0] ?? "");
  for (const { id, target, part: to } of relationshipsOf(doc, part)) {
    const bytes = to === null ? undefined : partBytes(doc, to);
    text = text.replaceAll(`"${id}"`, bytes?.ok === true ? `"${bytes.bytes.length}:${crc32(bytes.bytes)}"` : `"${target}"`);
  }
  return text;
}

export function slidesTwice({ was, now }: DeckLook): Finding[] {
  if (was === null) return [];
  const had = new Set(slidesNow(was, now).to.values());
  const fresh = now.deck.slides.filter((s) => !had.has(s) && slideWords(s).split(" ").length >= WORDS);
  const words = Map.groupBy(fresh, slideWords);
  const twice = [...words.values()].filter((all) => all.length > 1).flatMap((all) => {
    const signs = Map.groupBy(all, (s) => `${s.layout} ${signOf(now.doc, s.part) ?? s.part} ${s.notes === null ? "" : (signOf(now.doc, s.notes.part) ?? s.notes.part)}`);
    return [...signs.values()].filter((same) => same.length > 1);
  });
  const twins = new Set(twice.flat());
  /** Whether a slide follows the one like it, or the two stand in one run of slides that all came twice. */
  const isRun = (s: SlideModel, last: SlideModel | undefined): boolean =>
    last !== undefined && now.deck.slides.slice(now.deck.slides.indexOf(last) + 1, now.deck.slides.indexOf(s)).every((b) => twins.has(b));
  return twice.flatMap((all): Finding[] => {
    const [first] = all;
    const is = all.filter((s, k) => isRun(s, all[k - 1])).map((s) => slideName(now.deck, s));
    return is.length === 0 ? [] : [{
      key: `put twice ${first === undefined ? "" : cut(slideWords(first))}`,
      at: some(is),
      seen: `${is.length === 1 ? "it is" : "they are"} in all ${is.length === 1 ? "it holds" : "they hold"} the same as slide ${first === undefined ? "" : now.deck.slides.indexOf(first) + 1}, and new like it`,
      fix: `Take ${is.length === 1 ? "it" : "them"} out`,
      rank: 1,
    }];
  });
}
