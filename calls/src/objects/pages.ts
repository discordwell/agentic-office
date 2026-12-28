// The pages of a file's sections against those of the file before, each by the line that ends its section, and what
// stands out of a page's text that did not before.
import { wideTables, viewOf } from "@agentic-office/service/core";
import type { AnchorId } from "@agentic-office/types";
import { sectionsOf } from "../file.ts";
import type { Laid, Layout } from "../layout.ts";
import type { Section } from "../types.ts";
import { picturesOn, rounded } from "./pictures.ts";

const bodyOf = ({ lines }: Layout): readonly Laid[] => lines.filter((l) => l.scope === "body");
const isBreak = (l: Laid): boolean => l.kind === "section_mark";

/** The line each section ends with, by its place from 0: its break's, or the body's last; none for a break no line shows. */
function endsOf(layout: Layout): readonly (Laid | undefined)[] {
  const breaks = new Map(bodyOf(layout).filter(isBreak).map((l) => [l.line as string, l] as const));
  const ends = sectionsOf(layout).map((s) => (s.line === null ? undefined : breaks.get(s.line)));
  return [...ends.slice(0, -1), layout.end?.line];
}

/** The place, from 0, of the section a line of the body stands in. */
export const sectionAt = (layout: Layout, line: Laid): number => {
  const body = bodyOf(layout);
  const from = body.indexOf(line);
  const next = body.slice(from).find(isBreak);
  const at = next === undefined ? -1 : sectionsOf(layout).findIndex((s) => s.line === next.line);
  return at < 0 ? sectionsOf(layout).length - 1 : at;
};

const START: Readonly<Record<Section["start"], string>> = {
  nextPage: "on the next page",
  continuous: "on the same page",
  evenPage: "on an even page",
  oddPage: "on an odd page",
  nextColumn: "in the next column",
};
const size = (s: Section): string => `${rounded(s.width)} × ${rounded(s.height)} pt`;
const numbers = (s: Section): string => (s.numbersFrom === null ? "going on" : `from ${s.numbersFrom}`);

/** What differs between two pages, in words; null for nothing. */
function pageWords(was: Section, now: Section): string | null {
  const differs = (name: string, a: string, b: string): string[] => (a === b ? [] : [`${name} ${a} → ${b}`]);
  const margins = (["top", "right", "bottom", "left"] as const).flatMap((k) =>
    differs(`${k} margin`, `${rounded(was.margins[k])}`, `${rounded(now.margins[k])} pt`.replace(/ pt$/u, "")).map((x) => `${x} pt`),
  );
  const all = [
    ...differs("page", size(was), size(now)),
    ...margins,
    ...differs("columns", String(was.columns), String(now.columns)),
    ...differs("page numbers", numbers(was), numbers(now)),
    ...differs("starts", START[was.start], START[now.start]),
  ];
  return all.length === 0 ? null : all.join(" · ");
}

/** The lines whose sections have another page, each with what changed. `was`: a line's own in the file before. */
export function pagesChanged(before: Layout, after: Layout, was: ReadonlyMap<Laid, Laid>): ReadonlyMap<Laid, string> {
  const [old, now] = [sectionsOf(before), sectionsOf(after)];
  const [oldEnds, ends] = [endsOf(before), endsOf(after)];
  const out = new Map<Laid, string>();
  ends.forEach((end, k) => {
    // The last section is the last one's; any other is that whose break it ends with, and a new break ends a new one.
    if (end === undefined) return;
    const at = k === ends.length - 1 ? old.length - 1 : oldEnds.slice(0, -1).indexOf(was.get(end));
    const [a, b] = [old[at], now[k]];
    const what = a === undefined || b === undefined ? null : pageWords(a, b);
    if (what !== null) out.set(end, what);
  });
  return out;
}

/** The edit that gave a section its page, by the line that ends it. `typed`: the block by which each named its section. */
export function pageEdits(after: Layout, typed: ReadonlyMap<AnchorId, number>, lineNow: (a: AnchorId) => Laid | undefined): ReadonlyMap<Laid, number> {
  const ends = endsOf(after);
  return new Map(
    [...typed].flatMap(([a, edit]) => {
      const line = lineNow(a);
      const end = line === undefined ? undefined : ends[sectionAt(after, line)];
      return end === undefined ? [] : [[end, edit] as const];
    }),
  );
}

export interface TooWide {
  readonly line: Laid;
  readonly what: "table" | "picture";
  readonly width: number;
  readonly text: number;
}

/** The width of one column of a section's text. */
const columnOf = (s: Section): number => (s.width - s.margins.left - s.margins.right - (s.columns - 1) * 36) / s.columns;

/** The body's tables and pictures wider than their text. */
function wide(layout: Layout): TooWide[] {
  const body = bodyOf(layout);
  const tables = body.filter((l) => l.kind === "table" && l.path.length === 1);
  const sections = sectionsOf(layout);
  const textOf = (l: Laid): number => rounded(columnOf(sections[sectionAt(layout, l)] as Section));
  const over = wideTables(viewOf(layout.doc).wdoc).flatMap((t): TooWide[] => {
    const line = tables[t.at];
    return line === undefined ? [] : [{ line, what: "table", width: rounded(t.width), text: textOf(line) }];
  });
  const pictures = [...picturesOn(layout)].flatMap(([line, on]): TooWide[] => {
    if (line.scope !== "body" || line.kind === "row") return [];
    const [text, most] = [textOf(line), Math.max(0, ...on.flatMap((p) => (p.picture.floating ? [] : [p.picture.width])))];
    return most > text + 1 ? [{ line, what: "picture", width: most, text }] : [];
  });
  return [...over, ...pictures];
}

/** What is wider than its text now and was not before. */
export function outgrown(before: Layout, after: Layout, was: ReadonlyMap<Laid, Laid>): readonly TooWide[] {
  const had = new Set(wide(before).map((w) => w.line));
  return wide(after).filter((w) => !had.has(was.get(w.line) as Laid));
}
