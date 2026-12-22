// The places a new note goes that are no field and no quoted words to mark: beside another note or a black box, by its
// anchor, at a height of a page, or level with a line of one, near its right edge, as notes.md lists a note that is on
// no words. The mark then goes in the nearest free space, as any note's does (place.ts).
import { checkAnchor, type NotePlace } from "@agentic-office/types";
import type { PageModel, PdfModel } from "../read/index.ts";
import { placeAnchored } from "./inside.ts";
import { POINT, spotPoint } from "./printed-spot.ts";
import type { Hit } from "./quotes.ts";

/** By an anchor: beside a note (at its words, else its mark), on a black box, or in a place for an answer. */
export function besideNote(model: PdfModel, given: string): NotePlace | null {
  const parsed = checkAnchor(given.replace(/^\{|\}$/gu, ""));
  if (!parsed.ok) return null;
  const place = placeAnchored(model, parsed.anchor);
  if (place !== null) return place;
  for (const page of model.pages) {
    const box = page.darkBoxes.findIndex((b) => b.anchor === parsed.anchor);
    const rect = page.darkBoxes[box]?.rect;
    if (rect !== undefined)
      return { page: page.key, x: rect.x0, top: rect.top, words: [], quoted: "", box };
  }
  const n = model.notes.find((x) => x.anchor === parsed.anchor);
  if (n === undefined) return null;
  const first = n.on?.quads[0] ?? n.rect;
  return {
    page: n.page,
    x: first.x0,
    top: first.top,
    words: n.on?.quads ?? [],
    quoted: n.on?.quoted ?? "",
  };
}

const pointOn = (page: PageModel, down: number): NotePlace => ({
  page: page.key,
  ...spotPoint(page, down),
  words: [],
  quoted: "",
  spot: true,
});

/** A place on a page with no words to quote: `down` of the way from its top; null where the file has no such page. */
export function spotOn(
  model: PdfModel,
  spot: { readonly page: string; readonly down: number },
): NotePlace | null {
  const page = model.pages[Number.parseInt(spot.page, 10) - 1];
  return page === undefined ? null : pointOn(page, spot.down);
}

/** Near the page's right edge, its middle on the middle of the line quoted words are on; the note is on no words. */
export function levelOn({ page, line, top }: Hit): NotePlace {
  const rect = page.lines[line]?.rect ?? { top, bottom: top + POINT };
  return { ...pointOn(page, 0), top: (rect.top + rect.bottom - POINT) / 2 };
}
