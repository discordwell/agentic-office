// The tables of a deck whose cells no longer fit together since a script took a row or a column out by its XML: a merged
// cell that reaches over a row of its neighbour's and hides what stands there, a cell that was part of a merged one
// whose first row is gone and shows nothing, a width with no cells under it, which shows as an empty column, and a row
// with fewer cells than the others.
import { bodyWords, cut, every, slideName, some, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import type { PieceModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";

type Table = NonNullable<PieceModel["table"]>;
type Row = Table["rows"][number];

const wordsOf = (row: Row): string[] => row.cells.map((c) => bodyWords(c.text).trim());
const rowSaid = (row: Row): string => `"${cut(wordsOf(row).filter((w) => w !== "").join(" | "), 40)}"`;

/** The rows under one whose cell in a column goes on with it. */
function goesOn(t: Table, row: number, col: number): number {
  let n = 0;
  while (t.rows[row + n + 1]?.cells[col]?.vMerge === true) n++;
  return n;
}
/** The cell a merged one begins with, by its row; null where no cell above reaches so far. */
function beginsAt(t: Table, row: number, col: number): number | null {
  for (let r = row - 1; r >= 0; r--) {
    const c = t.rows[r]?.cells[col];
    if (c === undefined) return null;
    if (!c.vMerge) return c.rowSpan > row - r ? r : null;
  }
  return null;
}

interface Odd {
  readonly key: string;
  readonly seen: string;
  readonly fix: string;
}

/** What such a row showed in a column, by the old tables: the words of the merged cell that it was part of. */
function shownBefore(was: DeckRead, row: Row, col: number): string | null {
  const words = wordsOf(row).join("|");
  for (const { table } of was.deck.slides.flatMap((s) => every(s.pieces))) {
    const at = table?.rows.findIndex((r) => r.cells[col]?.vMerge === true && wordsOf(r).join("|") === words) ?? -1;
    const from = table === null || at < 0 ? null : beginsAt(table, at, col);
    if (table !== null && from !== null) return bodyWords(table.rows[from]?.cells[col]?.text ?? null).trim() || null;
  }
  return null;
}

function oddIn(t: Table, was: DeckRead | null): Odd[] {
  const has = Math.max(0, ...t.rows.map((r) => r.cells.length));
  const wide = t.cols.length - has;
  const short = t.rows.flatMap((r, i) => (r.cells.length < has ? [i + 1] : []));
  const grid: Odd[] = [
    ...(has > 0 && wide > 0
      ? [{ key: "wide", seen: `states ${t.cols.length} column widths for rows of ${has} ${has === 1 ? "cell" : "cells"}, and LibreOffice shows ${wide === 1 ? "an empty column" : `${wide} empty columns`} at its right`, fix: `Take the width${wide === 1 ? "" : "s"} of what is gone, ${wide === 1 ? "an <a:gridCol>" : `${wide} <a:gridCol>`}, out of its <a:tblGrid>` }]
      : []),
    ...(short.length > 0 && wide === 0 ? [{ key: `short ${short.join(" ")}`, seen: `has fewer cells in ${short.length === 1 ? "row" : "rows"} ${some(short.map(String))} than in the others`, fix: "Give each row a cell for each column, an empty one where it has nothing to show" }] : []),
  ];
  if (short.length > 0) return grid;
  const merged = t.rows.flatMap((row, r) =>
    row.cells.flatMap((c, col): Odd[] => {
      if (c.hMerge) return [];
      if (c.vMerge) {
        if (beginsAt(t, r, col) !== null || t.rows[r - 1]?.cells[col]?.vMerge === true) return [];
        const showed = was === null ? null : shownBefore(was, row, col);
        const what = showed === null ? "is part of a merged cell that begins in no row above it, and shows nothing" : `shows nothing where it showed "${cut(showed, 32)}": the merged cell began in a row that is gone`;
        const over = goesOn(t, r, col) + 1;
        return [{ key: `orphan ${rowSaid(row)} ${col}`, seen: `has a row, ${rowSaid(row)}, whose cell ${col + 1} ${what}`, fix: `Take vMerge off that cell${over > 1 ? `, give it rowSpan="${over}"` : ""} and write ${showed === null ? "what it is to show" : "those words"} in it` }];
      }
      const own = goesOn(t, r, col) + 1;
      if (c.rowSpan <= own) return [];
      const over = t.rows[r + own];
      const hid = over?.cells[col];
      const hides = hid === undefined ? "" : bodyWords(hid.text).trim();
      const name = `"${cut(bodyWords(c.text).trim(), 32)}"`;
      return hides === "" ? [] : [{ key: `over ${name} ${hides}`, seen: `has a merged cell, ${name}, that reaches over the row ${over === undefined ? "" : rowSaid(over)} and hides "${cut(hides, 32)}" there: a row was taken out from under it`, fix: own === 1 ? "Take rowSpan off it" : `Give it rowSpan="${own}"` }];
    }),
  );
  return [...grid, ...merged];
}

const oddTables = (read: DeckRead, was: DeckRead | null): { readonly at: string; readonly name: string; readonly odd: Odd }[] =>
  read.deck.slides.flatMap((s) => every(s.pieces).flatMap((p) => (p.table === null ? [] : oddIn(p.table, was).map((odd) => ({ at: slideName(read.deck, s), name: p.name, odd })))));

export function tableCells({ was, now }: DeckLook): Finding[] {
  const all = oddTables(now, was);
  if (all.length === 0) return [];
  const had = new Set((was === null ? [] : oddTables(was, null)).map((o) => `${o.name} ${o.odd.key}`));
  return all.flatMap(({ at, name, odd }) => (had.has(`${name} ${odd.key}`) ? [] : [{ key: `table cells ${name} ${odd.key}`, at, seen: `the table "${name}" ${odd.seen}`, fix: odd.fix, rank: 1 as const }]));
}
