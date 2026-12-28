// Places to fill in that people mark in words, "[Client]" or a row of dots, in the text of any format.
import { marksIn, readsAs } from "@agentic-office/service/core";
import type { Held, PlaceKind } from "./types.ts";

export interface Opening {
  readonly name: string;
  readonly place: PlaceKind;
  readonly mark: string;
  /** False: it may be a quotation as well. */
  readonly sure: boolean;
  readonly line: string | null;
}

/** A row of dots or of low lines, as on paper for a pen; not the dots that lead to a page's number. */
const DOTS = /(?<![.…_])(?:[.…]{4,}|…{2,}|_{4,})(?![.…_]|\s*\d+\s*$)/gu;

/** The words before a row of dots, which name it: "Date" of "Date: ……". */
const labelOf = (text: string): string =>
  text
    .replace(/^.*(?:[.…_]{4,}|\uFFFC|[,;.?!]\s)/su, "")
    .replace(/[\s:[(]+$/u, "")
    .trim()
    .split(/\s+/u)
    .slice(-5)
    .join(" ");

export function dotsIn(given: string, line: string | null): Opening[] {
  // "[____]" is a mark, and no row of dots beside it.
  const text = marksIn(given).reduce((t, m) => (readsAs(m) === null ? t : t.slice(0, m.from) + "\uFFFC".repeat(m.to - m.from) + t.slice(m.to)), given);
  return [...text.matchAll(DOTS)].map((m) => ({ name: labelOf(text.slice(0, m.index)), place: "typed", mark: m[0].slice(0, 4), sure: true, line }));
}
export const openIn = (text: string, line: string | null): Opening[] => [
  ...marksIn(text).flatMap((m): Opening[] => {
    const as = readsAs(m);
    return as === null ? [] : [{ name: m.name, place: "typed", mark: m.mark, sure: as === "sure", line }];
  }),
  ...dotsIn(text, line),
];

const PLACE: Readonly<Record<PlaceKind, string>> = { field: "a field to fill in", merge: "a merge field", typed: "a place to fill in" };

/** Each place once by its name and mark, with the lines it stands on. */
export function openingsHeld(found: readonly Opening[]): Held[] {
  return [...Map.groupBy(found, (f) => `${f.place} ${f.name.toLowerCase()} ${f.mark}`).values()].flatMap((all): Held[] => {
    const [first] = all;
    if (first === undefined) return [];
    const { name, place, mark, sure } = first;
    const on = all.length === 1 ? "" : ` in ${all.length} places`;
    const what = name === "" ? (mark === "" ? "A field to fill in" : `A place marked "${mark}"`) : `"${name}", ${PLACE[place]},`;
    const said = sure ? `${what} is still open${on}.` : `${mark}${on} may be a place to fill in that is still open, or a quotation.`;
    return [{ kind: "open_place", name, place, mark, sure, count: all.length, lines: [...new Set(all.flatMap((f) => f.line ?? []))], said }];
  });
}
