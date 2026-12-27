// Text boxes a change set on a PDF's page in letters smaller than anything the page itself prints: hard to read on
// paper, where the page's own small print is not. A label of a few words, or a note as large as that print, is no fault.
import { cut, pageName, some, wordsDrawn, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import type { PageModel } from "@agentic-office/service/core/pdf/read";
import type { PdfLook } from "./parts.ts";

/** Letters of this size, in points, are read on paper without effort by most. */
const EASY = 7.5;
/** How many words make a note that is read, and how many letters in one size are part of a page's print. */
const LEAST = { words: 4, letters: 20 };

interface Small {
  readonly page: PageModel;
  readonly words: string;
  readonly size: number;
  /** The smallest letters the page prints. */
  readonly print: number;
}

/** The smallest size a page prints a line's worth of letters in; null for a page without. */
function smallest(page: PageModel): number | null {
  const letters = new Map<number, number>();
  for (const s of page.lines.flatMap((l) => l.spans)) {
    const size = Math.round(s.size * 2) / 2;
    letters.set(size, (letters.get(size) ?? 0) + s.text.replace(/\s+/gu, "").length);
  }
  const sizes = [...letters].filter(([, n]) => n >= LEAST.letters).map(([size]) => size);
  return sizes.length === 0 ? null : Math.min(...sizes);
}

function smallOn({ doc, model }: PdfRead): Small[] {
  const pages = new Map(model.pages.map((p) => [p.key, p] as const));
  return model.notes.flatMap((n): Small[] => {
    const page = pages.get(n.page);
    const words = (n.text ?? "").trim();
    if (n.kind !== "free_text" || n.hidden || page === undefined || words.split(/\s+/u).length < LEAST.words) return [];
    const [size, print] = [Math.max(0, ...wordsDrawn(doc, n.ref, page).map((r) => r.size)), smallest(page)];
    return size === 0 || size > EASY || print === null || size > print - 1 ? [] : [{ page, words, size, print }];
  });
}

const points = (n: number): string => `${Math.round(n * 10) / 10} pt`;

export function smallNotes({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const had = new Set(was.model.notes.map((n) => (n.text ?? "").trim()));
  const small = smallOn(now).filter((s) => !had.has(s.words));
  const [first] = small;
  if (first === undefined) return [];
  const sizes = [...new Set([Math.min(...small.map((s) => s.size)), Math.max(...small.map((s) => s.size))].map(points))];
  const pages = [...new Set(small.map((s) => pageName(now.model, s.page)))];
  const [boxes, are, them] = small.length === 1 ? ["the text box", "is", "it"] : ["the text boxes", "are", "them"];
  return [
    {
      key: `small notes ${small.map((s) => s.words).join("|")}`,
      at: pages.length === 1 ? (pages[0] ?? "the file") : "the file",
      seen: `${boxes} ${some(small.map((s) => `"${cut(s.words, 32)}"`))} ${are} set in ${sizes.join(" to ")}, smaller than anything printed beside ${them}, and hard to read on paper`,
      fix: `Set ${them} in ${points(Math.max(...small.map((s) => s.print)))}, or as near to that as the room there allows, and make the box large enough`,
      rank: 3,
    },
  ];
}
