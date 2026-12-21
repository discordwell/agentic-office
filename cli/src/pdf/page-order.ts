// What page-order.md needs from the file's turn: the ink on each page that has no words, from the page as the PDF
// session's render draws it with no marks of ao's, so a scan, a drawing or a page of specks is told from a blank one;
// and of those with little ink a second, larger drawing, in which writing is told from specks. A page time ran out for
// is not drawn, and its line says it is not known to be blank.
import type { PdfProjection, PdfRenderInput } from "@agentic-office/contracts";
import {
  inkShare,
  LOOK_PX,
  lookOf,
  looksClose,
  pageWords,
  type PageInk,
} from "@agentic-office/service/ao/pdf";
import { beforeLimit, LATE, spans, type Limit } from "../limit.ts";
import type { PdfTurn } from "./engine.ts";

/** The long side the pages are drawn at for their ink: a speck of a point or two is a pixel. */
const INK_PX = 800;

/** Each of `pages` drawn `width` pixels on its long side, given to `use`, until the time runs out. */
async function drawnAt(
  t: PdfTurn,
  pages: readonly number[],
  width: number,
  limit: Limit,
  use: (page: number, png: Uint8Array) => void,
): Promise<void> {
  let next: PdfRenderInput | null =
    pages.length === 0 ? null : { pages: spans(pages), marks: "none", width };
  while (next !== null && limit.left() > 0) {
    const ask = next;
    const drawn = await beforeLimit(() => t.s.render(ask, t.call()), limit);
    if (drawn === LATE || "outcome" in drawn) break;
    for (const page of drawn.pages) use(page.page, page.png);
    next = drawn.next;
  }
}

/** The ink on each page of `x` with no words, by page number; a page not drawn is not there. */
export async function pageInk(
  t: PdfTurn,
  x: PdfProjection,
  limit: Limit,
): Promise<Map<number, PageInk>> {
  const ink = new Map<number, PageInk>();
  const asked = x.pages.filter((p) => pageWords(p).length === 0);
  await drawnAt(t, asked.map((p) => p.page), INK_PX, limit, (page, png) => {
    ink.set(page, { share: inkShare(png), look: null });
  });
  const close = asked.filter((p) => looksClose(p, x, ink.get(p.page)?.share ?? 1));
  await drawnAt(t, close.map((p) => p.page), LOOK_PX, limit, (page, png) => {
    ink.set(page, { share: ink.get(page)?.share ?? 0, look: lookOf(png) });
  });
  return ink;
}
