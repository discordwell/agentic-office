// Whether a new table fits on one page, so that keeping its rows together (NewBlock.kept) can hold: an estimate from
// its texts in the cells' size and its columns' widths, against the page's height less its margins. A table taller
// than a page breaks however it is kept, and a kept one first moves whole to a new page, leaving a gap: it is not kept,
// but its last row keeps with the note after it (NewBlock.withNext), so the note starts no page alone. keptWhole is
// the one rule of where a table may break: the save's keeps follow it and the look's notes judge by it.
import { effectiveProps, styleParaProps } from "../styles/index.ts";
import type { TableLook } from "../revisions/write/index.ts";
import { child } from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import type { Context } from "./targets.ts";

/** The most rows a table holds and is still kept whole on a page. */
const WHOLE_ROWS = 5;

/**
 * Whether a table of `rows` rows is kept whole on a page, where it fits; a longer one may break across pages, its
 * last two rows kept together, since kept whole it moves on whole and can leave much of a page empty.
 */
export const keptWhole = (rows: number): boolean => rows <= WHOLE_ROWS;

/** US Letter less one-inch margins, in twentieths of a point: the text height when the section names none. */
const TEXT_HEIGHT = 12960;
/** A character's width and a line's height as shares of the text size, about those of Word's usual faces. */
const CHAR = 0.5;
const LINE = 1.2;
/** A cell's room at its sides, Word's 0.075 in twice, in twentieths of a point. */
const SIDES = 216;

/** The body's text height: its last section's page height less its top and bottom margins. */
function textHeight(c: Context): number {
  const n = c.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return TEXT_HEIGHT;
  const sect = [...Array(n.t.count).keys()].filter((i) => n.name[i] === "w:sectPr").at(-1);
  if (sect === undefined) return TEXT_HEIGHT;
  const size = child(n, sect, "w:pgSz");
  const margin = child(n, sect, "w:pgMar");
  const page = size < 0 ? null : intAttr(n, size, "w", "h");
  const side = (k: string): number => Math.abs(margin < 0 ? 0 : (intAttr(n, margin, "w", k) ?? 0));
  const height = (page ?? 0) - side("top") - side("bottom");
  return page === null || height <= 0 ? TEXT_HEIGHT : height;
}

/** The cells' text size in points: the size their look names, else the body's. */
function pointsOf(c: Context, look: TableLook): number {
  const sz = look.cell.run.find((x) => x.name === "w:sz")?.xml ?? "";
  const named = Number(/w:val="(\d+)"/u.exec(sz)?.[1]);
  const body = Number(effectiveProps(c.wdoc.sheet, c.wdoc.sheet.defaultParagraph, null, {}).sz);
  const half =
    Number.isFinite(named) && named > 0 ? named : Number.isFinite(body) && body > 0 ? body : 22;
  return half / 2;
}

/** The lines a cell's text takes in a column `width` twentieths of a point wide, each paragraph a line at least. */
function linesOf(text: string, width: number, points: number): number {
  const per = Math.max(1, Math.floor((width - SIDES) / (CHAR * points * 20)));
  return text.split(/[\n¶↵]/u).reduce((n, p) => n + Math.max(1, Math.ceil(p.length / per)), 0);
}

/**
 * Whether `rows` set in `look`, and `more` lines after them, fit on one page by this estimate: each line in the cells'
 * size and line spacing, each row its cells' margins and their paragraphs' space after, and the space before its
 * line asks, which a new table sets itself.
 */
export function fitsOnPage(
  c: Context,
  rows: readonly (readonly string[])[],
  look: TableLook,
  more: number,
): boolean {
  const points = pointsOf(c, look);
  const spacing = styleParaProps(c.wdoc.sheet, look.cell.style);
  const single = points * LINE * 20;
  const line =
    spacing.line === undefined
      ? single
      : spacing.lineRule === "exact"
        ? spacing.line
        : spacing.lineRule === "atLeast"
          ? Math.max(spacing.line, single)
          : (single * spacing.line) / 240;
  const room = /<w:tblCellMar>[\s\S]*?<w:top w:w="(\d+)"/u.exec(look.tblPr)?.[1];
  const pad = 2 * Number(room ?? 0);
  const after = (look.cellAfter ?? look.cell.after ?? spacing.after ?? 0) + (look.cellBefore ?? 0);
  // A row of exact height is that high; one of at least a height, that high where its words take less.
  const tall = rows.reduce((h, r, i) => {
    const lines = Math.max(1, ...r.map((t, k) => linesOf(t, look.widths[k] ?? 0, points)));
    const own = look.heights?.[i];
    const words = lines * line + pad + after;
    const high = own === undefined || own === null ? 0 : own.points * 20;
    return h + (own?.rule === "exact" ? high : Math.max(words, high));
  }, 0);
  return tall + more * line <= textHeight(c);
}
