// A deck's drawn slides read against its pieces: each slide's legend, the slide each anchor is on, and the layout notes
// (deck-notes.ts). A PDF page is a slide only when the pages match the slides one for one, the visible ones or all;
// otherwise no page is named for a slide and no note is made.
import type { PageLegend } from "@agentic-office/contracts/render";
import { deckNotes, type SlideRead } from "./deck-notes.ts";
import type { DeckLayout, DeckSlide } from "./deck-types.ts";
import type { DrawnLine, DrawnPage, PagesRead } from "./facts.ts";
import { bodyLines, place } from "./place.ts";

/** The slide each page draws, in page order, or null when the pages do not match the slides. */
function slidesOf(pages: number, layout: DeckLayout): readonly DeckSlide[] | null {
  const shown = layout.slides.filter((s) => !s.hidden);
  if (pages === shown.length) return shown;
  return pages === layout.slides.length ? layout.slides : null;
}

const visual = (lines: readonly DrawnLine[]): DrawnLine[] =>
  [...lines].sort((a, b) => a.rect.top - b.rect.top || a.rect.x0 - b.rect.x0);

export function readDeckPages(pages: readonly DrawnPage[], layout: DeckLayout): PagesRead {
  const slides = slidesOf(pages.length, layout);
  const body = bodyLines(pages, null);
  const reads: SlideRead[] = pages.map((page, i) => {
    const slide = slides?.[i] ?? null;
    const lines = body[i] ?? [];
    const placed = place([lines], slide?.pieces.filter((p) => p.text !== "") ?? []);
    return { page, slide, lines, placed };
  });
  const legend: PageLegend[] = reads.map((r) => {
    const lines = visual(r.lines);
    const pieces = (r.slide?.pieces ?? []).filter((p) => r.placed.located.has(p.anchor));
    return {
      page: r.page.page,
      first: lines[0]?.text ?? null,
      last: lines.at(-1)?.text ?? null,
      starts: r.slide === null ? [] : [r.slide.anchor, ...pieces.map((p) => p.anchor)],
      slide: r.slide === null ? null : { number: r.slide.number, hidden: r.slide.hidden },
    };
  });
  const pageOf = (anchor: string): number => {
    const i = reads.findIndex(
      (r) => r.slide?.anchor === anchor || r.slide?.anchors.includes(anchor) === true,
    );
    return i < 0 ? 1 : i + 1;
  };
  const count = layout.slides.filter((s) => s.hidden).length;
  // Pages that match no slide list say nothing of which slides they hold.
  const hidden =
    count === 0 || slides === null
      ? null
      : { count, drawn: slides.length === layout.slides.length };
  return { legend, notes: slides === null ? [] : deckNotes(reads), hidden, pageOf };
}
