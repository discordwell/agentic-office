// A deck into which slides of another one were put that lay there when the request came: too few of that one's for it to
// be a document that this one was joined from (made-from.ts), and what they lost is told of nowhere else. Pictures that
// changed places on them are told of here for a joined deck too.
import { notesLeft, picturesCrossed, type Finding } from "@agentic-office/service/ao/check";
import type { Copy } from "./copy-of.ts";
import { readOf } from "./deck-shown.ts";
import { bytesOf, kindOf } from "./kinds.ts";

/** So many other decks are read. */
const DECKS = 6;

/** `from`: what the deck was made from, the first of them its own; `kept`: the copy of each document that lay there, by its path. */
export function broughtSlides(file: string, from: readonly Copy[], kept: ReadonlyMap<string, string>, nameOf: (file: string) => string): Finding[] {
  const [first] = from;
  if (kindOf(file) !== "pptx" || first === undefined) return [];
  const known = new Set(from.map((c) => c.path));
  const others = [...kept].filter(([was, at]) => kindOf(was) === "pptx" && at !== first.path).slice(0, DECKS);
  if (others.length === 0) return [];
  const [now, own] = [readOf(bytesOf(file)), readOf(bytesOf(first.path))];
  if (typeof now === "string" || typeof own === "string") return [];
  return others.flatMap(([was, at]) => {
    const other = readOf(bytesOf(at));
    if (typeof other === "string") return [];
    return [...picturesCrossed(other, now, own, nameOf(was)), ...(known.has(at) ? [] : notesLeft(other, now, own, nameOf(was)))];
  });
}
