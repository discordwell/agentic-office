// A deck into which slides of another one were put that lay there when the request came: too few of that one's for it to
// be a document that this one was joined from (made-from.ts), and what they lost is told of nowhere else. Pictures that
// changed places on them are told of here for a joined deck too, of whichever deck they came from.
import { notesLeft, picturesCrossed, type Finding } from "@agentic-office/service/ao/check";
import type { Copy } from "./copy-of.ts";
import { readDeckOf } from "@agentic-office/service/ao/found";
import { bytesOf, kindOf } from "./kinds.ts";

/** So many other decks are read. */
const DECKS = 6;

/** `from`: what the deck was made from, the first of them its own; `kept`: the copy of each document that lay there, by its path. */
export function broughtSlides(file: string, from: readonly Copy[], kept: ReadonlyMap<string, string>, nameOf: (file: string) => string): Finding[] {
  const [first] = from;
  if (kindOf(file) !== "pptx" || first === undefined) return [];
  const known = new Set(from.map((c) => c.path));
  // What it was made from alone, it is held against as it is.
  const others = [...kept].filter(([was, at]) => kindOf(was) === "pptx" && !(from.length === 1 && at === first.path)).slice(0, DECKS);
  if (others.length === 0) return [];
  const deckAt = (path: string): Exclude<ReturnType<typeof readDeckOf>, string>[] => {
    const read = readDeckOf(bytesOf(path));
    return typeof read === "string" ? [] : [read];
  };
  const [now] = deckAt(file);
  const owns = from.map((c) => ({ path: c.path, deck: deckAt(c.path) }));
  const own = owns[0]?.deck[0];
  if (now === undefined || own === undefined) return [];
  return others.flatMap(([was, at]) =>
    (owns.find((o) => o.path === at)?.deck ?? deckAt(at)).flatMap((other) => [
      ...picturesCrossed(other, now, owns.flatMap((o) => (o.path === at ? [] : o.deck)), nameOf(was)),
      ...(known.has(at) ? [] : notesLeft(other, now, own, nameOf(was))),
    ]),
  );
}
