// The pages of one long list, each headed by its letters, "Guests L to R": names went in or out, the rows moved on from
// page to page, and a heading stayed as it was. Told where every such heading of the old deck gave the letters of its page.
import { bodyWords, cut, type Finding } from "@agentic-office/service/ao/check";
import type { DeckModel, PieceModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";

const LETTERS = /(?<![\p{L}\p{N}])(\p{Lu})(?:\s?[–—-]\s?|\s(?:to|bis|à|a|til|till|tot|do)\s)(\p{Lu})(?![\p{L}\p{N}])/u;
/** The most letters of a heading, and the fewest names of a page. */
const [HEADING, NAMES] = [80, 4];

interface Page {
  readonly slide: number;
  readonly heading: string;
  /** The two letters that it gives, and the first and the last name under it. */
  readonly gives: readonly [string, string];
  readonly names: readonly [string, string];
}

const pieces = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...pieces(p.children)]);
const letterOf = (name: string): string => name.normalize("NFD").charAt(0).toUpperCase();

function pagesIn({ slides }: DeckModel): Page[] {
  return slides.flatMap((s, i): Page[] => {
    const all = s.hidden ? [] : pieces(s.pieces);
    const heading = all.flatMap((p) => (p.text === null ? [] : [bodyWords(p.text).trim()])).find((t) => t.length <= HEADING && LETTERS.test(t));
    const [, first, last] = LETTERS.exec(heading ?? "") ?? [];
    if (heading === undefined || first === undefined || last === undefined) return [];
    const names = all.flatMap((p) => (p.table?.rows ?? []).slice(1).flatMap(({ cells: [c] }) => (c === undefined ? [] : [bodyWords(c.text).trim()]))).filter((t) => /^\p{L}/u.test(t));
    const sorted = names.toSorted((a, b) => letterOf(a).localeCompare(letterOf(b), "en"));
    const [from, to] = [sorted[0], sorted.at(-1)];
    return names.length < NAMES || from === undefined || to === undefined ? [] : [{ slide: i + 1, heading, gives: [first, last], names: [from, to] }];
  });
}

const isTrue = ({ gives, names }: Page): boolean => gives.every((g, k) => letterOf(names[k] ?? "") === g);

export function letterHeads({ was, now }: DeckLook): Finding[] {
  const pages = was === null ? [] : pagesIn(now.deck).filter((p) => !isTrue(p));
  if (was === null || pages.length === 0) return [];
  const olds = pagesIn(was.deck);
  if (olds.length < 2 || !olds.every(isTrue)) return [];
  return pages.map(({ slide, heading, names: [from, to] }) => ({
    key: `letters ${heading}`,
    at: `slide ${slide}, "${cut(heading)}"`,
    seen: `the names under it go from "${cut(from)}" to "${cut(to)}" now`,
    fix: "Have it give the letters of its own page, as the others do",
    rank: 2,
  }));
}
