// The pages a save's fields, notes and stamps were written on, as the file numbers them after the same save changed its
// pages: a page list is written after them, so the receipt's lines for them name each page as the file has it now, or
// as taken out.
import { pageList, type ListedLine } from "@agentic-office/service/ao/pdf";

/** Each page the save kept, by its number before the save; its number now. */
export type PagesNow = ReadonlyMap<number, number>;

export const pagesNow = (list: readonly ListedLine[]): PagesNow =>
  new Map(list.flatMap((l, i) => (l.own === null ? [] : [[l.own, i + 1] as const])));

/** "pages 1-3"; `now` null where the save left the pages as they were. */
export function pagesWord(pages: readonly number[], now: PagesNow | null): string {
  const word = (ps: readonly number[]): string => `${ps.length === 1 ? "page" : "pages"} ${pageList(ps)}`;
  if (now === null) return word(pages);
  const kept = pages.flatMap((p) => now.get(p) ?? []).sort((a, b) => a - b);
  const out = pages.filter((p) => !now.has(p));
  return [
    ...(kept.length === 0 ? [] : [word(kept)]),
    ...(out.length === 0 ? [] : [`its old ${word(out)}, taken out in this save`]),
  ].join(" and ");
}
