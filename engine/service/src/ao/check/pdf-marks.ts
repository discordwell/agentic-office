// Marks set on a PDF's pages, as "DRAFT" across each: one drawn before the page's own ground or its scanned picture,
// which hides it, and one drawn over the page's words with nothing to see them through.
import type { PageMark, PageModel } from "../../core/pdf/read/index.ts";
import { cut, some, type Finding } from "./things.ts";

/** Words that a mark must spoil: over a word or two it stands as a stamp does. */
const SPOILT = 3;

const isIn = (old: PageModel | undefined, { text }: PageMark): boolean => old?.marks.some((m) => m.text === text) === true;

/** The marks across a page that something hides, and that the page as it was had not. */
export const newlyUnder = (p: PageModel, old: PageModel | undefined): PageMark[] => p.marks.filter((m) => m.across && m.under && !isIn(old, m));

/** The marks of a page that miss what they are set there for. `known`: the file as it was is. */
export function marksAmiss(at: string, p: PageModel, old: PageModel | undefined, known: boolean): Finding[] {
  const under = known ? newlyUnder(p, old) : [];
  const over = p.marks.filter((m) => m.spoils.length >= SPOILT && !isIn(old, m));
  return [
    ...(under.length === 0 ? [] : [{
      key: `mark_under ${at}`,
      at,
      seen: `${some(under.map((m) => `"${cut(m.text, 32)}"`))} ${under.length === 1 ? "lies" : "lie"} under the page's own drawing, where nobody sees ${under.length === 1 ? "it" : "them"}`,
      fix: "Draw it after the page's own drawing, see-through so that the words under it can be read (pypdf: page.merge_page(mark); PyMuPDF: overlay=True)",
      rank: 1 as const,
    }]),
    ...over.map((m) => ({
      key: `mark_over ${at} ${m.text}`,
      at,
      seen: `"${cut(m.text, 32)}" is drawn over the page's words with nothing to see them through, and hides parts of ${some(m.spoils.map((w) => `"${cut(w, 32)}"`))}`,
      fix: "Draw it see-through (reportlab: setFillAlpha(0.2); PyMuPDF: fill_opacity=0.2), or before the page's own drawing",
      rank: 1 as const,
    })),
  ];
}
