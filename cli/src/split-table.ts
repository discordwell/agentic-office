// A short table that starts near a drawn page's foot and splits, as the signature table under a letter does: what ao look
// says of it, with the word that keeps it whole and the one that takes the line that leads into the table along.
import { alongWith, type BreakNote } from "./lone-head.ts";
import {
  bodyFlags,
  GAP,
  norm,
  rowsIn,
  theTable,
  type BodyLine,
  type PageSpan,
  type PageText,
} from "./page-lines.ts";

/** A table of at most this many rows reads as one block, which a page break should not cut. */
const SHORT = 8;

/** Whether words of `line` stand together in `row`'s. */
const holds = (row: string, line: string): boolean => ` ${row} `.includes(` ${line} `);

/**
 * How far down the page the words over a table's `rows` end, the page's last ones, and how far the page's text runs, as
 * shares of its height; null where the drawing gives no places or the page holds nothing over them.
 */
function placeOf(page: PageText, keep: readonly boolean[], rows: readonly string[]) {
  const drawn = page.lines.flatMap((l, k) => {
    const foot = page.feet?.[k];
    return keep[k] === true && foot !== undefined ? [{ words: norm(l), foot }] : [];
  });
  const over = drawn.findLast((d) => !rows.some((r) => holds(r, d.words)));
  return over === undefined ? null : { over: over.foot, ends: Math.max(...drawn.map((d) => d.foot)) };
}

/** How far down the page its last words of a table's `rows` stand, as a share of its height; 0 for none. */
const downTo = (page: PageText, rows: readonly string[]): number =>
  Math.max(
    0,
    ...page.lines.flatMap((l, k) =>
      norm(l) !== "" && rows.some((r) => holds(r, norm(l))) ? [page.feet?.[k] ?? 0] : [],
    ),
  );

/**
 * Each table of at most SHORT rows whose first ones stand at a page's foot, under text that fills the page as far as a
 * page should be filled without them, and whose others end on the next page. Not one kept whole already, a sheet of
 * labels, or one too tall for a page. `spans`: each page's; `told`: those another note names the break before.
 */
export function splitTables(
  pages: readonly PageText[],
  spans: readonly (PageSpan | null)[],
  lines: readonly BodyLine[],
  told: ReadonlySet<number>,
): BreakNote[] {
  const flags = bodyFlags(pages);
  return pages.slice(1).flatMap((page, k): BreakNote[] => {
    if (told.has(k + 1)) return [];
    const [before, prev, s, next] = [pages[k], spans[k], spans[k + 1], spans[k + 2]];
    const at = prev === null || prev === undefined ? undefined : lines[prev.last];
    if (before?.page !== page.page - 1 || at?.row === undefined || at.row.labels) return [];
    const { table, repeats } = at.row;
    const rows = rowsIn(lines, table);
    const ends = lines.findLastIndex((l) => l.row?.table === table);
    // A page that opens with the row that repeats is found nowhere past the page before's end.
    const goesOn = s === null || s === undefined ? repeats : s.first <= ends;
    const over = rows.length - 1 - rows.indexOf(at.anchor);
    if (!goesOn || over === 0 || rows.length > SHORT || (next?.first ?? ends + 1) <= ends) return [];
    const own = lines.findIndex((l) => l.anchor === table && l.table !== undefined);
    if (lines[own]?.table?.whole === true) return [];
    const words = lines.flatMap((l) => (l.row?.table === table ? [l.words] : []));
    const place = placeOf(before, flags[k] ?? [], words);
    if (place === null || place.over < GAP) return [];
    if (place.ends - place.over + downTo(page, words) > 1) return [];
    // Rows with no words are found on neither page.
    const blank = rows.slice(-over).some((r) => lines.every((l) => l.anchor !== r || l.draws.words.length === 0));
    const rest = blank ? "end" : over === 1 ? "last row" : `last ${over} rows`;
    return [
      {
        next: k + 1,
        said: `page ${before.page}: ${theTable(lines, table)} starts near its foot and splits, its ${rest} on page ${page.page}: [kept on one page] on its ⟦table⟧ line keeps it whole${alongWith(lines, own, prev?.first ?? 0)}.`,
      },
    ];
  });
}
