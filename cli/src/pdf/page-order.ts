// What page-order.md needs from the file's turn: the ink on each page that has no words, from the page as the PDF
// session's render draws it with no marks of ao's, so a scan, a drawing or a page of specks is told from a blank one,
// and writing from specks. Of a long scan the pages that can be empty are drawn, not every one; a page not drawn says so.
import type { PdfProjection, PdfRenderInput } from "@agentic-office/contracts";
import {
  inkIn,
  isFull,
  LOOK_PX,
  looksClose,
  pageWords,
  type Ink,
  type PageInk,
} from "@agentic-office/service/ao/pdf";
import { beforeLimit, LATE, spans, type Limit } from "../limit.ts";
import type { PdfTurn } from "./engine.ts";

type Page = PdfProjection["pages"][number];

/** Full pages one after another, after which the pages stored in more bytes are not drawn; and how many are drawn at once. */
const FULL = 8;
const AT_ONCE = 4;

/** What each of `pages` holds when it is drawn, by page number; a page time ran out for is not there. */
async function inkOf(t: PdfTurn, x: PdfProjection, pages: readonly Page[], limit: Limit): Promise<Map<number, PageInk>> {
  const ink = new Map<number, PageInk>();
  let next: PdfRenderInput | null = { pages: spans(pages.map((p) => p.page)), marks: "none", width: LOOK_PX };
  while (next !== null && limit.left() > 0) {
    const ask: PdfRenderInput = next;
    const drawn = await beforeLimit(() => t.s.render(ask, t.call()), limit);
    if (drawn === LATE || "outcome" in drawn) break;
    for (const { page, png } of drawn.pages) {
      const p = pages.find((q) => q.page === page);
      if (p !== undefined) ink.set(page, inkIn(png, (share) => looksClose(p, x, share)));
    }
    next = drawn.next;
  }
  return ink;
}

/** The wordless pages in groups stored alike, in each the page that takes the fewest bytes first. */
function lightestFirst(pages: readonly Page[]): Page[][] {
  const groups = new Map<string, Page[]>();
  for (const p of pages.filter((q) => pageWords(q).length === 0)) {
    const as = p.stored?.as ?? "";
    groups.set(as, [...(groups.get(as) ?? []), p]);
  }
  const bytes = (p: Page): number => p.stored?.bytes ?? 0;
  return [...groups.values()].map((g) => g.sort((a, b) => bytes(a) - bytes(b) || a.page - b.page));
}

/**
 * The ink on each page of `x` with no words, by page number; a page time ran out for is not there. A scan takes a
 * tenth of a second and more a page to draw, so of pages stored alike the lightest are drawn first, and once FULL of
 * them in a row are full pages the heavier ones are left.
 */
export async function pageInk(t: PdfTurn, x: PdfProjection, limit: Limit): Promise<Map<number, Ink>> {
  const ink = new Map<number, Ink>();
  for (const group of lightestFirst(x.pages)) {
    let full = 0;
    for (let k = 0; k < group.length && full < FULL; k += AT_ONCE) {
      const some = group.slice(k, k + AT_ONCE);
      const drawn = await inkOf(t, x, some, limit);
      for (const [page, i] of drawn) ink.set(page, i);
      full = some.every((p) => isFull(drawn.get(p.page)?.share ?? 0)) ? full + some.length : 0;
      if (full >= FULL) for (const p of group.slice(k + AT_ONCE)) ink.set(p.page, "left");
    }
  }
  return ink;
}
