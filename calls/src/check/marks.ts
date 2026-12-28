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

/** A row of dots or of low lines, as on paper for a pen, by itself or in square brackets. */
export interface Row {
  readonly name: string;
  /** Its first signs: "____", "[……]". */
  readonly mark: string;
  readonly from: number;
  readonly to: number;
  /** It reads as a place, and not as somebody who trails off in a sentence. */
  readonly sure: boolean;
}

const ROW = /(?<![.…_])(?:[.…]{4,}|…{2,}|_{4,})(?![.…_])/gu;
/** What follows the dots of a list of contents: a page's number, in figures or Roman ones or as "A-1", and no year. */
const PAGE = /^\s*(?!(?:19|20)\d\d\s*$)(?:\d+|[ivxlc]+|\p{Lu}-?\d+)\s*$/u;

/** The words before a row of dots, which name it: "Date" of "Date: ……", and nothing of what stands before a tab or a line's end. */
const labelOf = (text: string): string =>
  text
    .replace(/[\s:⇥↵\uFFFC]+$/u, "")
    .replace(/^.*(?:[.…_]{4,}\]?|[\]}»>]|[\uFFFC↵⇥\n\t]|[,;.?!]\s)/su, "")
    .replace(/[\s:]+$/u, "")
    .trim()
    .split(/\s+/u)
    .slice(-5)
    .join(" ");

export function rowsIn(text: string): Row[] {
  const marks = marksIn(text).filter((m) => !/^[.…_\s]+$/u.test(m.name));
  return [...text.matchAll(ROW)].flatMap((m): Row[] => {
    let [from, to] = [m.index, m.index + m[0].length];
    if (marks.some((x) => x.from < to && from < x.to) || (!m[0].startsWith("_") && PAGE.test(text.slice(to)))) return [];
    const boxed = /\[\s*$/u.exec(text.slice(0, from));
    const end = boxed === null ? null : /^\s*\]/u.exec(text.slice(to));
    if (boxed !== null && end !== null) [from, to] = [boxed.index, to + end[0].length];
    const [before, first] = [text.slice(0, from), m[0].slice(0, 4)];
    const sure = m[0] !== "...." || !/\p{L}\s*$/u.test(before) || !/^\s*\p{Ll}/u.test(text.slice(to));
    return [{ name: labelOf(before), mark: end === null ? first : `[${first}]`, from, to, sure }];
  });
}
/** The marks that hold a name; one that holds a row alone is that row. */
export const namedIn = (text: string): ReturnType<typeof marksIn> => marksIn(text).filter((m) => !/^[.…_\s]{4,}$/u.test(m.name));

export const dotsIn = (text: string, line: string | null): Opening[] => rowsIn(text).flatMap(({ name, mark, sure }) => (sure ? [{ name, place: "typed", mark, sure, line }] : []));
export const openIn = (text: string, line: string | null): Opening[] => [
  ...namedIn(text).flatMap((m): Opening[] => {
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
