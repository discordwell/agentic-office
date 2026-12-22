// The page numbers a Word file's lists of contents give against the pages its headings are drawn on: a program that
// writes the list again without a layout guesses them.
import { cut, headingText, type Finding, type PagedContents, type PagedEntry } from "@agentic-office/service/ao/check";
import type { Laid } from "../page-note.ts";

/** Fewer headings found than this say nothing of how a list counts. */
const SEVERAL = 3;
/** Another program may end a page a few lines sooner or later, so an entry or two may be one page off. */
const OFF = 2;
const NAMED = 3;

/** The page, from 1, each heading is drawn on, by its words; none for words two headings say. */
function headingPages({ lines, placing }: Laid): Map<string, number> {
  const on = new Map<number, number>();
  placing.of.forEach((of, k) => of.forEach((at) => void (at >= 0 && !on.has(at) && on.set(at, k + 1))));
  const heads = lines.flatMap((l, at) => (l.heading === undefined ? [] : [{ text: headingText(l.words), page: on.get(at) }]));
  return new Map([...Map.groupBy(heads, (h) => h.text)].flatMap(([text, [h, ...more]]) => (h?.page === undefined || more.length > 0 ? [] : [[text, h.page]])));
}

interface Drawn extends PagedEntry {
  /** The number its heading's page shows. */
  readonly on: number;
}

/** The entries that give another page than their heading's, where they are more than another program's page ends make so. */
function astray(list: readonly PagedEntry[], restarts: boolean, pages: ReadonlyMap<string, number>): Drawn[] {
  const found = list.flatMap((e): Drawn[] => {
    const on = pages.get(e.text);
    return on === undefined ? [] : [{ ...e, on }];
  });
  if (found.length < SEVERAL) return [];
  const apart = found.map((e) => e.page - e.on).toSorted((a, b) => a - b);
  const shift = restarts ? (apart[Math.floor(apart.length / 2)] ?? 0) : 0;
  const wrong = found.map((e) => ({ ...e, on: e.on + shift })).filter((e) => e.page !== e.on);
  return wrong.some((e) => Math.abs(e.page - e.on) >= OFF) || wrong.length * 2 > found.length ? wrong : [];
}

export const listedAstray = ({ lists, restarts }: PagedContents, laid: Laid): Drawn[][] => {
  const pages = headingPages(laid);
  return lists.map((l) => astray(l, restarts, pages));
};

/** What each list says wrong now, where it was right before. */
export function listedSaid(now: readonly (readonly Drawn[])[], was: readonly (readonly Drawn[])[] | null): Finding[] {
  return now.flatMap((wrong, k): Finding[] => {
    if (wrong.length === 0 || (was?.[k]?.length ?? 0) > 0) return [];
    const each = wrong.slice(0, NAMED).map((e) => `page ${e.page} for "${cut(e.words, 40)}", which is on page ${e.on}`);
    const more = wrong.length - each.length;
    return [
      {
        key: `contents pages ${k}`,
        at: "the contents list, as LibreOffice ends the pages",
        seen: `it gives ${each.join(", ")}${more > 0 ? `, and ${more} more are off` : ""}`,
        fix: "Write the page each heading stands on, or have Word update the list, as it numbers its pages",
        rank: 1,
      },
    ];
  });
}
