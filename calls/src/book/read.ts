import type { Area } from "@agentic-office/types";
import type { Habits } from "@agentic-office/service/core/sml";
import { bookPlaceAt } from "../check/book.ts";
import { hintsIn, withHints, type HintAt } from "../hints.ts";
import type { ReadOptions, Refused } from "../types.ts";
import { addressOf, isPlace, meets, placeOf } from "./address.ts";
import { cellOf, commentsOn } from "./cells.ts";
import { factsOf, sheetSaid } from "./facts.ts";
import { linesIn, type Laid } from "./lines.ts";
import { listSaid, listsOf } from "./lists.ts";
import { bookReady, type Book } from "./open.ts";
import { isReader, readerOf } from "./reader.ts";
import { LIMIT_MS } from "./empty.ts";
import { sentence } from "./said.ts";
import { rowsOf } from "./rows.ts";
import { asOf, bookFor, inMemory } from "./session.ts";
import type { BookCell, BookLine, BookReading } from "./types.ts";

/** Every line of a workbook with no more cells than this is made at once and kept, whatever part of it is asked for. */
const FEW = 20_000;

const lineOf = ({ line, part, text, sheet, cells }: Laid): BookLine => ({ line, part, text, sheet, cells });

/** A workbook's lines, sheet by sheet as its folder has them, and the same cells as data. */
export async function readBook(file: Uint8Array, { only, part, find, list, where, from, count, country, now, timeZone }: ReadOptions = {}): Promise<BookReading | Refused> {
  const reader = readerOf({ country, now, timeZone });
  if (!isReader(reader)) return { ok: false, refused: [reader] };
  const opened = await bookReady(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const alone = { ok: true, format: "workbook", lines: [], lists: [], cells: [] } as const;
  const sheetsOf = (book: Book): BookReading["sheets"] => book.model.sheets.map((s) => sheetSaid(book, s, []));
  if (only === "facts") return { ...alone, sheets: sheetsOf(opened.book), facts: factsOf(opened.book) };
  if (list !== undefined) {
    const book = now === undefined ? opened.book : await bookFor(opened.book, reader, LIMIT_MS);
    const found = rowsOf(book.model, { list, where, from, count });
    if ("code" in found) return { ok: false, refused: [found] };
    return { ...alone, sheets: sheetsOf(book), lists: [listSaid(found.list)], facts: factsOf(book), rows: found.rows, found: found.found };
  }
  const then = now === undefined ? null : await asOf(opened, reader, LIMIT_MS);
  const read = then ?? inMemory(opened.file, opened.book);
  const { book, layout } = read;
  const dated = (c: BookCell): BookCell => {
    const why = then?.older?.get(addressOf(c.sheet, c.cell));
    return why === undefined ? c : { ...c, older: { code: why.code, said: sentence(why.why) } };
  };
  const { model } = book;
  const place = part === undefined ? null : placeOf(model, part);
  if (place !== null && !isPlace(place)) return { ok: false, refused: [{ edit: null, ...place }] };
  const few = model.sheets.reduce((n, s) => n + s.cells.count, 0) <= FEW;
  const { lines, said } = place === null || few ? read.lines : linesIn(layout, place.sheet, place.area);
  const sought = find?.toLowerCase();
  const given = lines.filter((l) => {
    if (place !== null && l.sheet !== place.sheet.name) return false;
    if (place !== null && place.area !== null && !l.areas.some((a) => place.area !== null && meets(a, place.area))) return false;
    return sought === undefined || l.text.toLowerCase().includes(sought);
  });
  return {
    ok: true,
    format: "workbook",
    lines: withHints(given.map(lineOf), hintsIn(book.doc), hintLine(book, lines)),
    sheets: model.sheets.map((s) => sheetSaid(book, s, said.get(s.name) ?? [])),
    lists: model.sheets.flatMap((s) => listsOf(model, s).map(listSaid)),
    cells: cellsOf(book.model, given, place?.area ?? null, reader.habits).map(dated),
    facts: factsOf(book),
  };
}

/** The line that a hint is on: a link's, a rule's by its cells, or the sheet's own for a box on it. */
function hintLine(book: Book, lines: readonly Laid[]): (h: HintAt) => string | null {
  const placeAt = bookPlaceAt(book);
  return (h) => {
    const at = placeAt(h);
    if (at === null) return null;
    const cells = at.cells?.split(" ")[0] ?? null;
    const own = lines.filter((l) => l.sheet === at.sheet);
    const of = h.what === "cell" ? own.find((l) => l.part === "rules" && l.text.trimStart().startsWith("validation ") && l.cells?.split(" ")[0] === cells) : own.find((l) => l.line === `link:${addressOf(at.sheet, cells ?? "")}`);
    return of?.line ?? own.find((l) => l.line === at.sheet)?.line ?? own[0]?.line ?? null;
  };
}

/** The cells of the lines that hold something or have a comment, each once, row by row, of the rows of `asked` alone. */
function cellsOf(model: Parameters<typeof cellOf>[0], lines: readonly Laid[], asked: Area | null, habits: Habits): BookCell[] {
  const on = Map.groupBy(
    lines.filter((l) => l.part === "cells"),
    (l) => l.sheet,
  );
  return model.sheets.flatMap((sheet) => {
    const comments = commentsOn(sheet);
    const rows = new Map<number, Set<number>>();
    for (const { areas } of on.get(sheet.name) ?? [])
      for (const a of areas)
        for (let row = Math.max(a.top, asked?.top ?? 1); row <= Math.min(a.bottom, asked?.bottom ?? Infinity); row++) {
          const cols = rows.get(row) ?? new Set<number>();
          rows.set(row, cols);
          for (let col = a.left; col <= a.right; col++) cols.add(col);
        }
    return [...rows]
      .toSorted((a, b) => a[0] - b[0])
      .flatMap(([row, cols]) =>
        [...cols]
          .toSorted((a, b) => a - b)
          .map((col) => cellOf(model, sheet, row, col, comments, habits))
          .filter((c) => c.value !== null || c.formula !== null || c.comments.length > 0),
      );
  });
}
