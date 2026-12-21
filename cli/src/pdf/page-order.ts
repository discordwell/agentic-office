// What page-order.md needs from the file's turn: the ink on each page that has no words, from the page as the PDF
// session's render draws it with no marks of ao's, so a scan, a drawing or a page of specks is told from a blank one.
// A page time ran out for is not drawn, and its line says it is not known to be blank.
import type { PdfProjection, PdfRenderInput } from "@agentic-office/contracts";
import { inkShare, pageWords } from "@agentic-office/service/ao/pdf";
import { beforeLimit, LATE, spans, type Limit } from "../limit.ts";
import type { PdfTurn } from "./engine.ts";

/** The long side the pages are drawn at for their ink: a speck of a point or two is a pixel. */
const INK_PX = 800;

/** The share of ink on each page of `x` with no words, by page number; a page not drawn is not there. */
export async function pageInk(
  t: PdfTurn,
  x: PdfProjection,
  limit: Limit,
): Promise<Map<number, number>> {
  const ink = new Map<number, number>();
  const asked = x.pages.filter((p) => pageWords(p).length === 0).map((p) => p.page);
  let next: PdfRenderInput | null =
    asked.length === 0 ? null : { pages: spans(asked), marks: "none", width: INK_PX };
  while (next !== null && limit.left() > 0) {
    const ask = next;
    const drawn = await beforeLimit(() => t.s.render(ask, t.call()), limit);
    if (drawn === LATE || "outcome" in drawn) break;
    for (const page of drawn.pages) ink.set(page.page, inkShare(page.png));
    next = drawn.next;
  }
  return ink;
}
