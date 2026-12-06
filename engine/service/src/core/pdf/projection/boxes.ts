// Covered text and black boxes in a read's words: where a box drawn over a page's text hides words, the block marks
// them where they stand; and each black box the page draws is said by where it sits and what it is over or beside, so
// an agent can find it and put a note at words by it. Naming only the pages with covered text would hide every box
// on a scanned page.
import type { Rect } from "@agentic-office/types";
import type { PageModel, TextLine } from "../read/index.ts";

const overlaps = (a: Rect, b: Rect): boolean =>
  a.x0 < b.x1 && b.x0 < a.x1 && a.top < b.bottom && b.top < a.bottom;

/** Where each covered run of `lines` stands in `text`, found in order: a block's text joins its lines in its own way. */
export function coveredIn(
  text: string,
  lines: readonly TextLine[],
): { readonly from: number; readonly to: number }[] {
  const out: { from: number; to: number }[] = [];
  let from = 0;
  for (const l of lines)
    for (const c of l.covered) {
      const words = l.text.slice(c.from, c.to);
      const at = words === "" ? -1 : text.indexOf(words, from);
      if (at < 0) continue;
      out.push({ from: at, to: at + words.length });
      from = at + words.length;
    }
  return out;
}

const short = (s: string): string => (s.length <= 60 ? s : `${s.slice(0, 59).trimEnd()}…`);

/**
 * One black box in words: the fifth of the page it sits in, whether it hides text, and the nearest line it leaves
 * readable, quoted, which a note can be put at.
 */
export function boxWords(page: PageModel, box: Rect, place: string): string {
  const over = page.lines.filter((l) => overlaps(l.rect, box));
  const hides = over.some((l) => l.covered.length > 0);
  const mid = (r: Rect): number => (r.top + r.bottom) / 2;
  const readable = page.lines.filter(
    (l) => !l.invisible && l.covered.length === 0 && l.text !== "",
  );
  const near = readable
    .map((l) => ({ l, d: Math.abs(mid(l.rect) - mid(box)) + (overlaps(l.rect, box) ? 0 : 1) }))
    .sort((a, b) => a.d - b.d)[0]?.l;
  // A box over a photograph hides no text, and the picture under it is whole in the file.
  const image = page.images.some((i) => overlaps(i.rect, box))
    ? "over an image, whose pixels under the box stay in the file"
    : null;
  const text = hides ? "over text it hides, still in the file" : null;
  const what =
    text !== null && image !== null ? `${text}, and ${image}` : (text ?? image ?? "over no text");
  return `${place}, ${what}${near === undefined ? "" : `; nearest readable line "${short(near.text)}"`}`;
}
