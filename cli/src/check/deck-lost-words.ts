// Words that stand in a slide's file and show nowhere: text with no run around it, which the slide is drawn without, and
// letters under a point, where a script wrote the points and the file counts hundredths of one.
import { some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import { attribute, childElements, isElement, packagePart, tagName, textContent, type XmlTokens } from "@agentic-office/service/core";
import type { DeckLook } from "./parts.ts";
import { quoted, slidesOf, type Spot } from "./said-once.ts";

/** What an `<a:t>` stands in. */
const HOLDERS: ReadonlySet<string> = new Set(["a:r", "a:fld"]);
/** The least size there is, one point (ECMA-376 Part 1, 20.1.10.72). */
const LEAST = 100;

interface Lost extends Spot {
  readonly words: string;
  /** The size as it is written; null of words with no run. */
  readonly size: string | null;
}

function lostOn(t: XmlTokens, slide: number): Lost[] {
  const out: Lost[] = [];
  for (let i = 0; i < t.count; i++) {
    if (!isElement(t, i) || tagName(t, i) !== "a:t") continue;
    const [run, words] = [t.parent[i] ?? -1, textContent(t, i).trim()];
    if (run < 0 || words === "") continue;
    const looks = childElements(t, run).find((k) => tagName(t, k) === "a:rPr");
    const size = looks === undefined ? null : (attribute(t, looks, "sz") ?? null);
    if (!HOLDERS.has(tagName(t, run))) out.push({ key: `no run ${words}`, slide, words, size: null });
    else if (size !== null && Number(size) < LEAST) out.push({ key: `no size ${words}`, slide, words, size });
  }
  return out;
}

function said(all: readonly Lost[]): Finding[] {
  const [first] = all;
  if (first === undefined) return [];
  const words = some([...new Set(all.map((x) => quoted(x.words, 32)))]);
  const place = { key: first.key, at: slidesOf(all), rank: 1 } as const;
  if (first.size === null) return [{ ...place, seen: `the words ${words} stand in the file and show nowhere, as there is no run around them`, fix: "Put them in a run: <a:r><a:t>" }];
  const points = Number(first.size);
  return [{ ...place, seen: `the words ${words} are too small to see: sz="${first.size}" is ${points / 100} pt, as the file counts hundredths of a point`, fix: `Write the size times 100, sz="${points * 100}" for ${points} pt` }];
}

const lostIn = ({ doc, deck }: DeckRead): Lost[] =>
  deck.slides.flatMap((s, i) => {
    const t = packagePart(doc, s.part)?.xml?.tokens;
    return t === undefined ? [] : lostOn(t, i + 1);
  });

export function wordsLost({ was, now }: DeckLook): Finding[] {
  const had = new Set(was === null ? [] : lostIn(was).map((x) => x.key));
  const anew = lostIn(now).filter((x) => !had.has(x.key));
  return [...Map.groupBy(anew, (x) => x.size === null).values()].flatMap(said);
}
