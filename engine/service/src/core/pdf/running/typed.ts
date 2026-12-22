// A line typed on a page that is one of the lines that run in the margins of the file's pages: it goes where theirs
// stand, in their look, and not among the page's text; one the page has already is not printed twice.
import type { NewLine } from "../print/index.ts";
import type { PageModel, PdfModel } from "../read/index.ts";
import { runningLines, type RunLine } from "./lines.ts";
import type { RunText } from "./plan.ts";

const words = (s: string): string => s.toLowerCase().replace(/\d+/gu, "#").replace(/\s+/gu, " ").trim();
/** The line's words, or those of one of its parts, that are `text` but for the figures. */
function saying(l: RunLine, text: string): RunLine | null {
  if (words(l.parts.map((p) => p.text).join(" ")) === words(text) && l.parts.length === 1) return l;
  const part = l.parts.find((p) => words(p.text) === words(text));
  return part === undefined ? null : { ...l, parts: [{ ...part, under: 0 }] };
}

/** Whether a line says nothing of its place or look, and is no heading or entry. */
const plain = (l: NewLine): boolean => l.heading === 0 && l.number === null && Object.values(l.said).every((v) => v === null);

/** The new lines of a file's pages that run on its other pages. */
export class TypedRuns {
  private readonly model: PdfModel;
  private lines: Map<number, RunLine[]> | null = null;
  constructor(model: PdfModel) {
    this.model = model;
  }
  /** Where the page has the line's words already, as it prints them; or the line as it runs elsewhere; null for no such line. */
  of(l: NewLine, page: PageModel): { readonly there: string } | RunText | null {
    if (!plain(l)) return null;
    const there = page.stamps.flatMap((s) => [s.text, ...s.parts.map((p) => p.text)]).find((t) => words(t) === words(l.text));
    const { pages } = this.model;
    if (there !== undefined) return { there };
    this.lines ??= runningLines(this.model, new Map(pages.map((_, k) => [k, k + 1])), pages.length);
    const here = pages.indexOf(page);
    const near = [...this.lines].sort(([a], [b]) => Math.abs(a - here) - Math.abs(b - here));
    for (const [from, lines] of near)
      for (const line of from === here ? [] : lines) {
        const one = saying(line, l.text);
        if (one !== null) return { line: one, from, texts: [l.text] };
      }
    return null;
  }
}
