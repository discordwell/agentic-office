// The empty rows under a table's first one, as a form to fill in by hand has them: they draw no words, so where a page
// ends among them is known by the room under the first row alone.
import { headAlone, loneHeads, type BreakNote } from "./lone-head.ts";
import { rowsIn, type BodyLine, type PageSpan } from "./page-lines.ts";
import type { Laid } from "./page-note.ts";

/** The room between the foot of the last words on page `i` and the page's foot, and how high those words are, in points. */
function roomOn({ pages, lines, placing }: Laid, i: number, last: number): { readonly under: number; readonly line: number } | null {
  const page = pages[i];
  const section = lines.slice(last).find((l) => l.foot !== undefined);
  if (page?.feet === undefined || section?.foot === undefined || section.high === undefined || section.columns === true) return null;
  const own = page.lines.flatMap((_, k) => {
    const [top, foot] = [page.tops?.[k], page.feet?.[k]];
    return placing.body[i]?.[k] === true && top !== undefined && foot !== undefined ? [{ foot, line: foot - top }] : [];
  });
  const foot = Math.max(...own.map((o) => o.foot));
  const line = Math.max(...own.filter((o) => o.foot === foot).map((o) => o.line));
  return own.length === 0 ? null : { under: (section.foot - foot) * section.high, line: line * section.high };
}

/** A line that shows nothing a page's end could be told by. */
const isEmpty = (l: BodyLine | undefined): boolean => l !== undefined && l.draws.words.length === 0 && l.draws.object !== true;

/**
 * The first row of a table that ends page `i`, by its line's index, where the row under it is empty and the page has no
 * room for it; "under" where the empty row stands there too, or may, and null where the page does not end so.
 */
function emptyRow(laid: Laid, i: number): number | "under" | null {
  const { lines, placing } = laid;
  const of = placing.of[i] ?? [];
  const last = Math.max(-1, ...of);
  const head = lines[last]?.row;
  if (head === undefined) return null;
  const [first, second] = rowsIn(lines, head.table);
  const next = lines.findIndex((l) => l.anchor === second);
  if (lines[last]?.anchor !== first || next <= last || !lines.filter((l) => l.anchor === second).every(isEmpty)) return null;
  const after = placing.ends[i];
  // The page after draws no words, or its first ones are known to follow the row.
  const follows = after == null ? !(placing.body[i + 1] ?? [true]).includes(true) : !after.within && after.last === last;
  const strange = of.some((k, n) => k < 0 && placing.body[i]?.[n] === true);
  const room = roomOn(laid, i, last);
  if (!follows || strange || room === null) return "under";
  return room.under < Math.max(room.line, lines[next]?.tall ?? 0) ? last : "under";
}

/**
 * Each table whose first row ends a page alone, the row under it an empty one too. `pages`: each span's page number;
 * `laid`: the drawn pages, one a span, none where the drawing gives no places.
 */
export function headsAlone(pages: readonly number[], spans: readonly (PageSpan | null)[], laid: Laid): BreakNote[] {
  const { lines, placing } = laid;
  const byWords = loneHeads(pages, spans, lines);
  return spans.slice(1).flatMap((_, i): BreakNote[] => {
    const at = laid.pages[i] === undefined ? null : emptyRow(laid, i);
    if (at === null) return byWords.filter((h) => h.next === i + 1);
    if (at === "under") return [];
    const from = Math.min(...(placing.of[i] ?? []).filter((k) => k >= 0));
    return headAlone(lines, at, pages[i] ?? 0, from).map((said) => ({ next: i + 1, said }));
  });
}
