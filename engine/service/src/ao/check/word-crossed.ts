// Word files joined by a script that puts one's paragraphs behind the other's: a picture, a link, a chart or a note is
// named in a paragraph by a number (r:id, w:id) that stands for a part of its own file. In the other file the number
// often stands for another part, so the paragraph shows that one's picture, and nothing of its own is there. Sure where
// what stands in its place is another source's and its own stands nowhere. A list is named so too (w:numId): one of bullets
// shows the other file's numbers and counts on from them, or no mark where that file has no such list.
import type { OpenDocument } from "@agentic-office/contracts";
import { listLevel } from "../../core/index.ts";
import { cut, some, type Finding, type Thing, type ThingKind } from "./things.ts";
import { wordRead, type TextPara } from "./word-read.ts";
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
const FIX = "Join the files with `ao new <file> --from <files>`, which takes each one's own along, or give what each paragraph names a number of its own in the joined file";

/** The list a paragraph names itself, not by its style, and its level there. */
interface Ref {
  readonly id: number;
  readonly level: number;
}
function refOf({ para: { numPr } }: TextPara): Ref | null {
  return numPr === null || (numPr.numId ?? 0) === 0 ? null : { id: numPr.numId ?? 0, level: numPr.ilvl ?? 0 };
}
/** A file's paragraphs that name a list, by their words, but for words that stand there twice. */
function itemsOf(doc: OpenDocument): ReadonlyMap<string, { readonly p: TextPara; readonly ref: Ref }> {
  const said = Map.groupBy(wordRead(doc).paras.filter((p) => p.said !== ""), (p) => p.said);
  return new Map(
    [...said].flatMap(([words, [p, ...more]]) => {
      const ref = p === undefined || more.length > 0 ? null : refOf(p);
      return p === undefined || ref === null ? [] : [[words, { p, ref }] as const];
    }),
  );
}
/** The way a list marks its items: by numbers, by letters, by bullets of whatever look, or not at all. */
function wayOf({ label }: TextPara): string {
  const mark = label?.trim() ?? "";
  if (mark === "") return "";
  return /[\p{L}\d]/u.test(mark) ? mark.replace(/\d+/gu, "1").replace(/\p{L}+/gu, "a") : "•";
}

/** How a file marks the items of a list of this number; null where it has none. */
function markedBy(doc: OpenDocument, { id, level }: Ref): string | null {
  const { numbering, sheet } = wordRead(doc).view.wdoc;
  const by = listLevel(numbering, sheet, id, level);
  return by === undefined ? null : `${by.fmt} ${by.text}`;
}

/** The first item of each list of `was` that is marked in another way in the joined file `now`, where its number is another
 *  file's list or none: a list that somebody marked anew, or another version of the file did, is their own. */
function crossedLists(was: OpenDocument, others: readonly OpenDocument[], now: OpenDocument): { readonly own: TextPara; readonly here: TextPara }[] {
  const seen = new Set<number>();
  const items = itemsOf(now);
  const elsewhere = new Set(others.flatMap((o) => wordRead(o).paras.map((p) => p.said)));
  return [...itemsOf(was)].flatMap(([words, { p: own, ref }]) => {
    const there = items.get(words);
    if (there === undefined || elsewhere.has(words) || seen.has(ref.id) || there.ref.id !== ref.id || there.ref.level !== ref.level) return [];
    if (wayOf(own) === "" || wayOf(own) === wayOf(there.p)) return [];
    const mark = markedBy(now, ref);
    if (mark !== null && !others.some((o) => markedBy(o, ref) === mark)) return [];
    seen.add(ref.id);
    return [{ own, here: there.p }];
  });
}
const markOf = ({ label }: TextPara, way: string): string => (way === "" ? "no mark" : way === "•" ? "a bullet" : `"${label?.trim() ?? ""}"`);

/** What of each source stands in the joined file `now` as another's. */
export function crossedInJoin(sources: readonly Source[], now: OpenDocument): Finding[] {
  const olds = sources.map(({ name, doc }) => {
    const things = numbered(doc);
    return { name, things, has: new Set([...things.values()].map(sameOf)) };
  });
  const things = numbered(now);
  const has = new Set([...things.values()].map(sameOf));
  const turned = sources.flatMap(({ name, doc }): Finding[] => {
    const found = crossedLists(doc, sources.flatMap((s) => (s.doc === doc ? [] : [s.doc])), now);
    if (found.length === 0) return [];
    const each = found.map(({ own, here }) => `its list from "${cut(own.said)}" shows ${markOf(here, wayOf(here))} here where it had ${markOf(own, wayOf(own))}`);
    return [{ key: `crossed lists ${name}`, at: name, seen: `${some(each)}, as the number its paragraphs name it by (w:numId) means another list there, or none`, fix: FIX, rank: 0 }];
  });
  const lostIn = olds.flatMap((old): Finding[] => {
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
      fix: FIX,
      rank: 0,
    }];
  });
  return [...lostIn, ...turned];
}
