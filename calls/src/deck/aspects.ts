// What a line of a deck says, taken apart: what it is, where it stands, its looks and its words, each of which may be
// another one by itself, and is then a change of its own.
import { matchText } from "@agentic-office/contracts/marks";
import { sameKind } from "@agentic-office/deck/facts";
import { pieceHeadOf, wordsAt } from "@agentic-office/service/ao/deck";
import type { Laid } from "./lines.ts";

export interface Aspects {
  readonly label: string;
  /** "x 0.50 y 2.00 w 3.00 h 1.00 · turned 15°"; "" for a line that says none. */
  readonly place: string;
  readonly facts: readonly string[];
  /** As the line shows them, with their marks; null for a line that holds none. */
  readonly words: string | null;
}

const PLACE = / · (x \S+ y \S+ w [\d.]+ h [\d.]+)/u;
const TURNED = /^(?:turned|flipped) /u;
/** At each ` · ` that stands in no quotes. */
const parted = (text: string): string[] => text.split(/ · (?=(?:[^"]*"(?:[^"\\]|\\.)*")*[^"]*$)/u);

export function aspectsOf({ kind, mark }: Pick<Laid, "kind" | "mark">, text: string): Aspects {
  if (kind === "slide") {
    const [label = "", ...facts] = parted(text);
    return { label, place: "", facts, words: null };
  }
  if (kind !== "box") return { label: mark, place: "", facts: [], words: text.slice(mark.length) };
  const { label, facts } = pieceHeadOf(text);
  const at = wordsAt(text);
  return {
    label,
    place: [PLACE.exec(at < 0 ? text : text.slice(0, at))?.[1] ?? "", ...facts.filter((f) => TURNED.test(f))].filter((x) => x !== "").join(" · "),
    facts: facts.filter((f) => !TURNED.test(f)),
    words: at < 0 ? null : text.slice(at + 2),
  };
}

/** What a box is, without what lines under it say too: a chart's title and its points, a table's rows and columns. */
export const kindIn = ({ label }: Aspects): string =>
  label.replace(/^((?:[\w ]+ · )?chart, [^"·]*?)(?:, "(?:[^"\\]|\\.)*")?, \d+ series(?: × \d+ categories)?$/u, "$1").replace(/(^|· )table \d+ × \d+/u, "$1table");

/** Its words as they are read; "" for none. */
export const readIn = ({ words }: Aspects): string => (words === null ? "" : matchText(words));

/** A box's line without its place, its facts or its words. */
export function without({ label, place, facts, words }: Aspects, { place: noPlace = false, facts: noFacts = false, words: noWords = false }: { readonly place?: boolean; readonly facts?: boolean; readonly words?: boolean }): string {
  const head = [label, ...(noPlace || place === "" ? [] : [place]), ...(noFacts ? [] : facts)].join(" · ");
  return words === null || noWords ? head : `${head}: ${words}`;
}

/** Whether two facts answer one question: a box's as the folder knows them, a slide's by the word they begin with. */
const isSame = (a: string, b: string): boolean => a === b || sameKind(a, b) || (/^(?:layout|section|background|transition) /u.test(a) && a.split(" ")[0] === b.split(" ")[0]);
const saidOf = (fact: string): string => fact.replace(/^layout /u, "on the layout ").replace(/^section /u, "in the section ");

/** The facts that differ, in the older line's order: "text 18 pt → 24 pt", "hidden", "centered taken off"; null for none. */
export function factsSaid(old: readonly string[], is: readonly string[]): string | null {
  // A line may have two facts of one kind, a picture's crop and what is left of it.
  const [was, now] = [old.filter((f) => !is.includes(f)), is.filter((f) => !old.includes(f))];
  const other = (list: readonly string[], f: string): string | undefined => list.find((x) => isSame(x, f));
  const changed = was.flatMap((f) => {
    const its = other(now, f);
    if (its === undefined) return [f === "hidden" ? "shown again" : f.startsWith("section ") ? "in no section" : `${saidOf(f)} taken off`];
    if (/^(?:layout|section) /u.test(its)) return [saidOf(its)];
    const first = `${f.split(" ")[0] ?? ""} `;
    return [`${f} → ${its.startsWith(first) ? its.slice(first.length) : its}`];
  });
  const all = [...changed, ...now.filter((f) => other(was, f) === undefined).map(saidOf)];
  return all.length === 0 ? null : all.join(", ");
}
