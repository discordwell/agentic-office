// Pictures that a script left on their cells while the lines they belong to went elsewhere, as rows went in or out or the
// list was sorted: each photo of a price list then stands beside another product.
import { columnLetters } from "@agentic-office/types";
import { shownText } from "../../core/regions/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { hungPictures, type Hung } from "./book-drawn.ts";
import type { BookRead } from "./book-things.ts";
import { sameRow, type Sheets } from "./book-shifted.ts";
import { cut, type Finding } from "./things.ts";

/** The first words of a row, by which a person knows it. */
const wordsOf = (model: WorkbookModel, s: SheetModel, row: number): string =>
  s.cells.row(row).flatMap((c) => (c.input.kind === "text" ? [shownText(c, model).shown.trim()] : [])).find((t) => t !== "") ?? "";

function leftOn(x: Sheets, s: SheetModel, to: SheetModel, had: readonly Hung[], has: readonly Hung[]): Finding[] {
  const [rows, cols] = [x.rows(s), x.cols(s)];
  const lines = new Map([...rows.now, ...[...rows.sorted].map(([is, was]) => [was, is] as const)]);
  const hangs = (same: string, row: number, col: number): boolean => has.some((h) => h.same === same && h.row === row && h.col === col);
  // One that lies in its row is that row's; so is each of several down a column. A logo in the first row is the sheet's.
  const ofRows = had.filter((p) => p.row > (s.used?.top ?? 1) && (p.inRow || had.some((o) => o.col === p.col && o.row !== p.row)) && hangs(p.same, p.row, p.col));
  const left = ofRows.flatMap((p) => {
    const [row, col, words] = [lines.get(p.row), cols.now.get(p.col) ?? p.col, wordsOf(x.was, s, p.row)];
    if (row === undefined || (row === p.row && col === p.col) || words === "" || hangs(p.same, row, col) || !sameRow(x, s, to, p.row, row)) return [];
    return [{ words, was: p, row, col }];
  });
  const [first] = left;
  if (first === undefined) return [];
  const [one, cell] = [left.length === 1, (row: number, col: number): string => `${columnLetters(col)}${String(row)}`];
  const moved = left.every((l) => l.row === l.was.row) ? "columns" : left.every((l) => l.col === l.was.col) ? "rows" : "rows and columns";
  const orphans = ofRows.some((p) => !lines.has(p.row) && wordsOf(x.was, s, p.row) !== "");
  return [
    {
      key: `shifted pictures ${s.name}`,
      at: `sheet "${to.name}"`,
      seen: `${moved} moved and left ${one ? "a picture where it was: the one" : `${String(left.length)} pictures where they were: the one`} of the line "${cut(first.words)}" is on ${cell(first.was.row, first.was.col)}, and its place is ${cell(first.row, first.col)} now`,
      fix: `Move ${one ? "the picture" : "each picture"} with its line${orphans ? ", and take out that of a line that went" : ""} (openpyxl: image.anchor._from.row and .col, and image.anchor.to's where it has one, count from 0)`,
      rank: 1,
    },
  ];
}

export function picturesLeft(x: Sheets, was: BookRead, now: BookRead): Finding[] {
  const had = hungPictures(was.doc, was.model);
  if (had.size === 0) return [];
  const has = hungPictures(now.doc, now.model);
  return [...x.now].flatMap(([s, to]) => leftOn(x, s, to, had.get(s) ?? [], has.get(to) ?? []));
}
