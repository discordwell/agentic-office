// A block that stands at its own place on the page, such as a notice at its foot, is one frame that its paragraphs
// share: Word joins neighbours whose w:framePr are the same (ECMA-376 17.3.1.11). A new paragraph among them without
// it parts the block, and Word draws what follows as another one.
import { child, children, type Named } from "../wml/index.ts";
import { attributesOf, elementRange } from "../xml/index.ts";

/** Paragraph `p`'s own frame, or -1; a drop cap's is its letter's alone. */
function frameOf(n: Named, p: number): number {
  const pPr = p < 0 || n.name[p] !== "w:p" ? -1 : child(n, p, "w:pPr");
  const el = pPr < 0 ? -1 : child(n, pPr, "w:framePr");
  return el < 0 || attributesOf(n.t, el).some((a) => a.name.endsWith(":dropCap") && a.raw !== "none") ? -1 : el;
}

const wordsOf = (n: Named, el: number): string =>
  attributesOf(n.t, el)
    .map((x) => `${x.name}=${x.raw}`)
    .sort()
    .join(" ");
/** Paragraph `p`'s frame as words that those of one block share, "" for none. */
export function frameWords(n: Named, p: number): string {
  const el = frameOf(n, p);
  return el < 0 ? "" : wordsOf(n, el);
}

/**
 * The w:framePr a new paragraph next to paragraph `p` takes, as markup: that of the paragraphs it goes between where
 * they share one, or of the one whose place it takes (`goes`: the batch deletes it); "" elsewhere.
 */
export function frameAround(n: Named, p: number, after: boolean, goes: (p: number) => boolean): string {
  const all = children(n, n.t.parent[p] ?? -1);
  const other = all[all.indexOf(p) + (after ? 1 : -1)] ?? -1;
  const framed = [p, other].map((x) => ({ x, frame: frameOf(n, x) })).filter((f) => f.frame >= 0);
  const [one, two] = framed;
  if (one === undefined) return "";
  const from =
    two !== undefined && wordsOf(n, one.frame) === wordsOf(n, two.frame) ? one : framed.find((f) => goes(f.x));
  if (from === undefined) return "";
  const r = elementRange(n.t, from.frame);
  return n.t.source.slice(r.from, r.to);
}
