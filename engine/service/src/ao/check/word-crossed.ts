// Word files joined by a script that puts one's paragraphs behind the other's: a picture, a link, a chart or a note is
// named in a paragraph by a number (r:id, w:id) that stands for a part of its own file. In the other file the number
// often stands for another part, so the paragraph shows that one's picture, and nothing of its own is there. Sure where
// what stands in its place is another source's and its own stands nowhere.
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, some, type Finding, type Thing, type ThingKind } from "./things.ts";
import { wordRead } from "./word-read.ts";
import { wordHolding } from "./word-things.ts";

export interface Source {
  /** What an answer calls it. */
  readonly name: string;
  readonly doc: OpenDocument;
}

const NUMBERED: ReadonlySet<ThingKind> = new Set(["picture", "chart", "diagram", "object", "link", "footnote", "endnote", "comment"]);

/** The things of a file's text that a number stands for, each by its kind, the words it stands at and which of them it is there. */
function numbered(doc: OpenDocument): ReadonlyMap<string, Thing> {
  const seen = new Map<string, number>();
  return new Map(
    wordHolding(wordRead(doc), null).things.flatMap((t): [string, Thing][] => {
      if (!NUMBERED.has(t.kind) || t.home !== "the text" || t.same === "") return [];
      const at = `${t.kind} ${t.place}`;
      const nth = (seen.get(at) ?? 0) + 1;
      seen.set(at, nth);
      return [[`${at} ${nth}`, t]];
    }),
  );
}

/** What a reader knows it by: its own words, or where it stands for one without. */
const nameOf = ({ kind, words, place }: Thing): string => `its ${kind} ${words === "" ? place : `"${cut(words)}"`}`;
const sameOf = (t: Thing): string => `${t.kind} ${t.same}`;

/** What of each source stands in the joined file `now` as another's. */
export function crossedInJoin(sources: readonly Source[], now: OpenDocument): Finding[] {
  const olds = sources.map(({ name, doc }) => {
    const things = numbered(doc);
    return { name, things, has: new Set([...things.values()].map(sameOf)) };
  });
  const things = numbered(now);
  const has = new Set([...things.values()].map(sameOf));
  return olds.flatMap((old): Finding[] => {
    const others = olds.filter((o) => o !== old);
    const lost = [...old.things].flatMap(([at, own]) => {
      const here = things.get(at);
      if (here === undefined || has.has(sameOf(own)) || old.has.has(sameOf(here)) || others.some((o) => o.things.has(at))) return [];
      const from = others.find((o) => o.has.has(sameOf(here)));
      return from === undefined ? [] : [{ own, from: from.name }];
    });
    if (lost.length === 0) return [];
    const one = lost.length === 1;
    return [{
      key: `crossed ${old.name}`,
      at: old.name,
      seen: `${some(lost.map(({ own }) => nameOf(own)))} ${one ? "is" : "are"} not in this file: ${some([...new Set(lost.map((l) => l.from))])}'s ${one ? "stands in its place" : "stand in their places"}, as the numbers its paragraphs name such things by (r:id, w:id) mean others there`,
      fix: "Join the files with `ao new <file> --from <files>`, which takes each one's own along, or give what each paragraph names a number of its own in the joined file",
      rank: 0,
    }];
  });
}
