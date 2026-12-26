// A new slide that a change put into a deck twice, as a script leaves it that ran once more on what it had written: the two
// are the same in all they hold, notes too. A slide copied from one the deck had may be meant, and so may an empty one.
import { cut, slideName, slidesNow, slideWords, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { crc32, partBytes, partXml, relationshipsOf } from "@agentic-office/service/core/opc";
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
  return twice.map((all) => {
    const [first, ...again] = all;
    const is = again.map((s) => slideName(now.deck, s));
    return {
      key: `put twice ${first === undefined ? "" : cut(slideWords(first))}`,
      at: some(is),
      seen: `${is.length === 1 ? "it is" : "they are"} in all ${is.length === 1 ? "it holds" : "they hold"} the same as slide ${first === undefined ? "" : now.deck.slides.indexOf(first) + 1}, and new like it`,
      fix: `Take ${is.length === 1 ? "it" : "them"} out`,
      rank: 1,
    };
  });
}
