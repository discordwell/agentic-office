import type { ReadOptions, Refused } from "../types.ts";
import { isPlace, meets, placeOf } from "./address.ts";
import { cellOf, commentsOn } from "./cells.ts";
import { factsOf, sheetSaid } from "./facts.ts";
import { saidOf, type Laid } from "./lines.ts";
import { listSaid, listsOf } from "./lists.ts";
import { bookIn } from "./open.ts";
import { inMemory } from "./session.ts";
import type { BookCell, BookLine, BookReading } from "./types.ts";

const lineOf = ({ line, part, text, sheet, cells }: Laid): BookLine => ({ line, part, text, sheet, cells });

/** A workbook's lines, sheet by sheet as its folder has them, and the same cells as data. */
export async function readBook(file: Uint8Array, { part, find }: ReadOptions = {}): Promise<BookReading | Refused> {
  const opened = bookIn(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const { book } = opened;
  const { model } = book;
  const place = part === undefined ? null : placeOf(model, part);
  if (place !== null && !isPlace(place)) return { ok: false, refused: [{ edit: null, ...place }] };
  const { lines, layout } = inMemory(opened.file, book);
  const said = saidOf(layout);
  const sought = find?.toLowerCase();
  const given = lines.filter((l) => {
    if (place !== null && l.sheet !== place.sheet.name) return false;
    if (place !== null && place.area !== null && !l.areas.some((a) => place.area !== null && meets(a, place.area))) return false;
    return sought === undefined || l.text.toLowerCase().includes(sought);
  });
  return {
    ok: true,
    format: "workbook",
    lines: given.map(lineOf),
    sheets: model.sheets.map((s) => sheetSaid(book, s, said.get(s.name) ?? [])),
    lists: model.sheets.flatMap((s) => listsOf(model, s).map(listSaid)),
    cells: cellsOf(book.model, given),
    facts: factsOf(book),
  };
}

/** The cells of the lines that hold something or have a comment, each once, row by row. */
function cellsOf(model: Parameters<typeof cellOf>[0], lines: readonly Laid[]): BookCell[] {
  const on = Map.groupBy(
    lines.filter((l) => l.part === "cells"),
    (l) => l.sheet,
  );
  return model.sheets.flatMap((sheet) => {
    const comments = commentsOn(sheet);
    const rows = new Map<number, Set<number>>();
    for (const { areas } of on.get(sheet.name) ?? [])
      for (const a of areas)
        for (let row = a.top; row <= a.bottom; row++) {
          const cols = rows.get(row) ?? new Set<number>();
          rows.set(row, cols);
          for (let col = a.left; col <= a.right; col++) cols.add(col);
        }
    return [...rows]
      .toSorted((a, b) => a[0] - b[0])
      .flatMap(([row, cols]) =>
        [...cols]
          .toSorted((a, b) => a - b)
          .map((col) => cellOf(model, sheet, row, col, comments))
          .filter((c) => c.value !== null || c.formula !== null || c.comments.length > 0),
      );
  });
}
