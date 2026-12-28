// A line of a page's file that prints several rows, a table's or a heading's, with rows put in or taken out: which of
// the new text's rows are the page's, and which are new and where they go.
import type { NewLine } from "../print/index.ts";
import { matched } from "./alike.ts";
import { kept, wordEdits, type Edit } from "./diff.ts";
import type { AskedLine } from "./index.ts";
import type { Page } from "./page.ts";
import type { PrintedBlock } from "./printed.ts";

const ROW = " · ";
const NOTHING: NewLine["said"] = { down: null, across: null, side: null, size: null, colour: null, bold: null, italic: null, font: null };

/** The rows of `now` that stand for each of `was`, -1 for one that none does. */
function paired(was: readonly string[], now: readonly string[]): number[] {
  const at = kept(was, now);
  for (let i = 0; i < was.length;) {
    let end = i;
    while (end < was.length && (at[end] ?? -1) < 0) end++;
    if (end > i) {
      const [from, to] = [(i === 0 ? -1 : (at[i - 1] ?? -1)) + 1, end === was.length ? now.length : (at[end] ?? now.length)];
      matched(was.slice(i, end), now.slice(from, to)).forEach((k, n) => (at[i + n] = k < 0 ? -1 : from + k));
    }
    i = Math.max(end, i + 1);
  }
  return at;
}

/** A changed line's rows as the page's own with their words now, and those put in; null where none is put in, or one is gone. */
export function rowsPutIn(b: PrintedBlock, asked: AskedLine, now: string): { readonly own: string; readonly fresh: readonly NewLine[] } | null {
  const [was, is] = [b.text.split(ROW), now.split(ROW).map((r) => r.trim())];
  if (!b.parted || is.length <= was.length || is.includes("")) return null;
  const at = paired(was, is);
  if (at.includes(-1)) return null;
  const fresh: NewLine[] = [];
  is.forEach((text, k) => {
    if (at.includes(k)) return;
    const row = at.findLastIndex((x) => x < k);
    const last = fresh.at(-1);
    const cells = text.split(" | ");
    fresh.push({
      page: asked.page,
      under: asked.block,
      after: last?.row === row ? last : null,
      text,
      number: null,
      heading: b.view.kind === "heading" ? 2 : 0,
      said: NOTHING,
      row,
      cells: cells.length > 1 ? cells : null,
    });
  });
  return { own: at.map((k) => is[k] ?? "").join(ROW), fresh };
}

/** The edits that take rows out of a line that prints several, each with its words, and word the others as they are now; null where none goes. */
export function rowsTakenOut(b: PrintedBlock, now: string): readonly Edit[] | null {
  const [was, is] = [b.text.split(ROW), now.split(ROW).map((r) => r.trim())];
  if (!b.parted || is.length >= was.length || is.includes("")) return null;
  const at = paired(is, was);
  if (at.includes(-1)) return null;
  let from = 0;
  const edits = was.map((row, k): readonly Edit[] | null => {
    const start = from;
    from += row.length + ROW.length;
    const n = at.indexOf(k);
    if (n < 0) return [{ from: start, to: start + row.length, text: "" }];
    return wordEdits(row, is[n] ?? "", row.includes(" | "))?.map((e) => ({ ...e, from: e.from + start, to: e.to + start })) ?? null;
  });
  return edits.every((e) => e !== null) ? edits.flat() : null;
}

/** A line that ends in an entry's dots and page number. */
const LISTED = /(?:[.…·_‥]\s*){3,}(?:\d{1,4}|[ivxlc]+)$/u;
/** Its page number after a line's own words, with dots, a bar or a space between. */
const NUMBER = /^(\s*\|\s*|\s*(?:[.…·_‥]\s*){3,}|\s+)(\d{1,4}|[ivxlc]+)$/u;

/**
 * A line of the page's text that is asked to end in a page number, as an entry of a contents list does: the number is
 * set where those of the entries stand. Null for any other change, as for a figure after words on a page with no list.
 */
export function entryMade(p: Page, b: PrintedBlock, asked: AskedLine, now: string): NewLine | null {
  const [, between, number] = b.parted || !now.startsWith(b.text) ? [] : (NUMBER.exec(now.slice(b.text.length)) ?? []);
  if (between === undefined || number === undefined || LISTED.test(b.text)) return null;
  const listed = p.page.lines.some((l) => LISTED.test(l.text.trim()));
  if (between.trim() === "" && !listed) return null;
  return { page: asked.page, under: asked.block, after: null, text: b.text, number, heading: 0, said: NOTHING, row: null, cells: null, mends: true };
}
