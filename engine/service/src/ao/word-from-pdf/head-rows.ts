// The head rows of a file's tables, which a table that goes on over the pages repeats at the top of each: no running
// heads, though they stand there page after page. They are the first line of words of what the pages' reader took for a
// table, and lines of a page's head that stand on another page one beside another too, lower down under its text.
import type { PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";

/** The share of a page's height at its top and at its foot where running heads and feet stand (inferred). */
export const ZONE = 0.15;
/** Points within which two lines stand at one place across the page, or as far down from two others. */
const NEAR = 1.5;

export const plain = (s: string): string => s.normalize("NFKC").replace(/\s+/gu, " ").trim();

const firstRows = (model: PdfModel): string[] =>
  model.pages.flatMap((p) =>
    p.blocks.flatMap((b) => {
      const ls = b.kind === "table" ? b.lines.flatMap((i) => p.lines[i] ?? []) : [];
      const top = Math.min(...ls.map((l) => l.base));
      const first = ls.filter((l) => l.base - top <= 2).sort((x, y) => x.rect.x0 - y.rect.x0);
      return ls.length === 0 ? [] : [plain(first.map((l) => l.text).join(" ")), ...first.map((l) => plain(l.text))];
    }),
  );

/** The lines of a page's head that stand on `other` as well, each at its place across the page and all as far down, side by side under other lines. */
function lowerOn(other: readonly TextLine[], head: readonly TextLine[]): TextLine[] {
  const pairs = head.flatMap((a) =>
    other.flatMap((b) => (plain(b.text) === plain(a.text) && Math.abs(a.rect.x0 - b.rect.x0) <= NEAR && b.base > a.base + NEAR ? [{ a, down: b.base - a.base }] : [])),
  );
  return pairs.flatMap(({ a, down }) => {
    const its = pairs.filter((p) => Math.abs(p.down - down) <= NEAR).map((p) => p.a);
    const top = Math.min(...its.map((l) => l.base)) + down;
    const beside = its.some((l) => Math.abs(l.rect.x0 - a.rect.x0) > NEAR);
    return beside && other.some((l) => l.dir === 0 && l.base < top - NEAR && !its.some((i) => plain(i.text) === plain(l.text))) ? [a] : [];
  });
}

/** What the head rows of the file's tables say, whole and line by line. */
export function tableHeads(model: PdfModel): Set<string> {
  const heads = model.pages.map((p) => p.lines.filter((l) => l.dir === 0 && l.rect.bottom <= ZONE * displaySize(p).h));
  const again = model.pages.flatMap((p) => heads.flatMap((head) => (head.length < 2 ? [] : lowerOn(p.lines, head))));
  return new Set([...firstRows(model), ...again.map((l) => plain(l.text))]);
}
