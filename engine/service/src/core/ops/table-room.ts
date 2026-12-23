// Which of the body's tables are wider than their page's text, or than its columns where it runs in several, by the
// widths the file holds: how far each runs past the right margin, how many of its columns fall off the page, and widths
// that fit it, in the room the page has and in the room the page turned to landscape has, no column narrower than its
// longest word where the words allow. A table a little past the margin is as its author set it: Word's own tables stand
// out by their cells' padding. Those that Word sizes itself, that take a share of the page or that float are left out.
import { attr, child, rowWidth, setupOf, gridWidths } from "../wml/index.ts";
import type { Named, WDoc, WTable } from "../wml/index.ts";
import { intAttr } from "../wml/names.ts";
import { bodyChild, sectionFrom } from "./section.ts";
import { indentOf, wordSized } from "./section-tables.ts";
import { cellLookOf, fitted, overBy, wordFloors } from "./table-fit.ts";
import { columnsOf } from "./table-page.ts";

/** A table past the right margin by no more than this, a quarter inch in twentieths of a point, is set so. */
const ON_PURPOSE = 360;
/** An edge within this many twentieths of a point of the page's is on the page. */
const EDGE = 20;

/** A table's columns fitted to a room, in points; `whole`: no column is narrower than its longest word. */
export interface TableFit {
  readonly room: number;
  readonly widths: readonly number[];
  readonly whole: boolean;
}
/** A body table wider than its page's text; lengths in points. */
export interface WideTable {
  /** Its place among the body's tables, from 0. */
  readonly at: number;
  readonly width: number;
  /** How far its right edge runs past the right margin, or past the column it stands in. */
  readonly past: number;
  /** Whether the text round it runs in several columns, `fit.room` the widest of them. */
  readonly columns: boolean;
  /** How many of its last columns end past the page's edge. */
  readonly lost: number;
  readonly fit: TableFit;
  /** The same on its section's page turned to landscape; null where it lies so already, and in columns. */
  readonly turned: TableFit | null;
}

/** The table's width as the file sets it: the least of its grid's, its widest row's cells' and its own. */
function widthOf(n: Named, t: WTable, grid: readonly number[]): number {
  const rows = t.rows.flatMap((r) => {
    const w = rowWidth(
      n,
      r.cells.map((c) => c.at),
    );
    return w?.unit === "dxa" && w.value > 0 ? [w.value] : [];
  });
  const tblW = child(n, child(n, t.at, "w:tblPr"), "w:tblW");
  const own =
    tblW >= 0 && (attr(n, tblW, "w", "type") ?? "dxa") === "dxa" ? intAttr(n, tblW, "w", "w") : 0;
  return Math.min(
    grid.reduce((a, b) => a + b, 0),
    ...(rows.length === 0 ? [] : [Math.max(...rows)]),
    ...(own === null || own <= 0 ? [] : [own]),
  );
}

/** Where the table's left edge stands from the left margin, in a text `text` wide. */
function startOf(n: Named, t: WTable, width: number, text: number): number {
  const tblPr = child(n, t.at, "w:tblPr");
  const jc = child(n, tblPr, "w:jc");
  const align = jc < 0 ? null : attr(n, jc, "w", "val");
  if (align === "center") return (text - width) / 2;
  if (align === "right" || align === "end") return text - width;
  return indentOf(n, t);
}

/** Each row's words by grid column; a cell over several columns sets no one column's width. */
function wordsIn(t: WTable, columns: number): string[][] {
  return t.rows.map((r) => {
    const out = Array.from({ length: columns }, () => "");
    let at = 0;
    for (const c of r.cells) {
      if (c.span === 1 && at < columns)
        out[at] = c.blocks
          .flatMap((b) => (b.k === "p" ? b.pieces : []))
          .map((p) => (p.k === "text" ? p.text : " "))
          .join("");
      at += c.span;
    }
    return out;
  });
}

/** The body's tables wider than their page's text by more than one is set past it on purpose, in order. */
export function wideTables(wdoc: WDoc): WideTable[] {
  const body = wdoc.stories.find((s) => s.scope === "body");
  const n = body?.named;
  if (body === undefined || n === undefined) return [];
  const tables = body.blocks.flatMap((b) => (b.k === "tbl" ? [b] : []));
  return tables.flatMap((t, at): WideTable[] => {
    const sect = sectionFrom(n, bodyChild(n, t.at));
    const grid = gridWidths(n, t.at);
    const floats = child(n, child(n, t.at, "w:tblPr"), "w:tblpPr") >= 0;
    if (sect < 0 || grid.length === 0 || floats || wordSized(n, t)) return [];
    if (t.rows.every((r) => r.mark?.kind === "del")) return [];
    const setup = setupOf(n, sect);
    const { width: page, height, margins } = setup;
    // Which of several columns it stands in only a laid out page tells: the widest is the one sure to be too narrow.
    const { widths, space } = columnsOf(n, sect, setup);
    const text = Math.max(...widths);
    const width = widthOf(n, t, grid);
    const start = startOf(n, t, width, text);
    const past = start + width - text;
    if (past <= Math.max(ON_PURPOSE, space)) return [];
    let edge = margins.left + start;
    const share = width / grid.reduce((a, b) => a + b, 0);
    const lost = grid.filter((w) => (edge += w * share) > page + EDGE).length;
    const points = cellLookOf(wdoc.sheet, n, t, t.styleId).points;
    const floors = wordFloors(wordsIn(t, grid.length), points);
    const fit = (room: number): TableFit => ({
      room: room / 20,
      widths: fitted(grid, floors, room).map((w) => Math.floor(w / 20)),
      whole: overBy(floors, room) === 0,
    });
    const columns = widths.length > 1;
    const turned = columns || page >= height ? null : fit(height - margins.top - margins.bottom);
    return [{ at, width: width / 20, past: past / 20, columns, lost, fit: fit(text), turned }];
  });
}
