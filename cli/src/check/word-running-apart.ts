// A header or footer of a Word file that read alike in several of its sections, or on their first page and the others,
// and was reworded in some only: each is a part of the file of its own, and a script writes the one it knows of. A line
// that holds the whole of another's, "Yearly report 2031, tables" beside "Yearly report 2031", read alike as far as that goes.
import { headsShown, listed, wordRead, type Finding, type Head } from "@agentic-office/service/ao/check";
import type { WordLook } from "./parts.ts";
import { apart, type Place } from "./reworded-apart.ts";

const ON: Readonly<Record<Head["pages"], string>> = { every: "", first: "first page", other: "other pages", odd: "odd pages", even: "even pages" };
/** 'the footer of the first page', 'the footer of section 2', 'the footer of the other pages of section 2'. */
function placed({ at, section, pages }: Head, sections: number): string {
  const of = [...(ON[pages] === "" ? [] : [`the ${ON[pages]}`]), ...(sections > 1 ? [`section ${section}`] : [])];
  return ["the " + at, ...of].join(" of ");
}

/** So many words a line has at least that others may hold whole: a shorter one stands in many lines by chance. */
const HELD = 3;
/** Whether a line is another with words before or after it. */
const holds = (line: string, old: string): boolean =>
  (old.match(/[\p{L}\p{N}]+/gu) ?? []).length >= HELD &&
  ((line.startsWith(old) && /^[^\p{L}\p{N}]/u.test(line.slice(old.length))) || (line.endsWith(old) && /[^\p{L}\p{N}]$/u.test(line.slice(0, -old.length))));

const homeOf = (h: Head): string => `${h.at} ${h.section} ${h.pages}`;
const sectionsOf = (heads: readonly Head[]): number => Math.max(0, ...heads.map((h) => h.section));

export function headsApart({ was, now }: WordLook): Finding[] {
  if (was === null) return [];
  const [before, after] = [headsShown(wordRead(was)), headsShown(wordRead(now))];
  const count = sectionsOf(before);
  if (new Set(before.map((h) => h.scope)).size < 2 || count !== sectionsOf(after)) return [];
  const homes = new Map(after.map((h) => [homeOf(h), h] as const));
  // A part that several sections show is one place.
  const seen = new Set<string>();
  const lines = before.flatMap((h) => {
    const own = homes.get(homeOf(h));
    const parts = `${h.scope} ${own?.scope ?? ""}`;
    if (own === undefined || seen.has(parts) || own.lines.length !== h.lines.length) return [];
    seen.add(parts);
    return h.lines.map((line, k) => ({ line, at: h.at, place: { at: placed(h, count), now: own.lines[k] ?? "" } satisfies Place<string> }));
  });
  return [...Map.groupBy(lines.filter((l) => /\p{L}{3}/u.test(l.line)), (l) => `${l.at} ${l.line}`).values()].flatMap((g): Finding[] => {
    const [{ line: old, at } = { line: "", at: "header" }] = g;
    const longer = lines.filter((l) => l.at === at && l.place.now === l.line && holds(l.line, old)).map((l) => ({ at: l.place.at, now: old }));
    const found = apart(old, [...g.map((l) => l.place), ...longer]);
    if (found === null) return [];
    const [one, more] = [found.left.length === 1, found.put.length === 1];
    return [
      {
        key: `running apart ${old}`,
        at: listed(found.left),
        seen: `still ${one ? "reads" : "read"} ${found.old}, where ${listed(found.put)} ${more ? "reads" : "read"} ${found.new} now, and ${longer.length > 0 ? "all of them held the same words" : "they were the same"} before`,
        fix: `Write ${longer.length > 0 ? "those words" : "it"} alike in each`,
        rank: 1,
      },
    ];
  });
}
