// A workbook's printed pages read against its sheets: the converter prints each sheet that holds something, in tab
// order, each from a new page. A sheet's first page is the first page, at or after the sheet before's, that shows a
// text only that sheet holds; when every sheet that prints is found so, each sheet's pages are known, and the notes
// say how many pages each prints on. Cells printed as ### are counted on every page, a chart that draws nothing in
// its plot or is split across pages is named (sheet-charts.ts), and so is a sheet printed small or a page of one
// stray row or column (sheet-print.ts), and values printed against the next column's text (sheet-touch.ts).
import type { LayoutNote, PageLegend } from "@agentic-office/contracts/render";
import type { Touching } from "../core/regions/touching.ts";
import type { DrawnLine, DrawnPage, PagesRead } from "./facts.ts";
import { normal } from "./pages.ts";
import { bodyLines } from "./place.ts";
import { cellLines, chartNotes, type SheetChart } from "./sheet-charts.ts";
import { printNotes, type PrintedCell, type SheetPages } from "./sheet-print.ts";
import { touchNotes } from "./sheet-touch.ts";

export interface SheetText {
  readonly name: string;
  /** It prints: a visible worksheet that holds a cell, or a visible chart sheet. */
  readonly prints: boolean;
  /** Its text cells' values, in row order. */
  readonly texts: readonly string[];
  /** Its cells' most common font size, in points. */
  readonly fontSize: number;
  readonly fitWidth: boolean;
  readonly cells: readonly PrintedCell[];
  readonly touching: readonly Touching[];
}

export interface SheetLayout {
  readonly sheets: readonly SheetText[];
  readonly charts: readonly SheetChart[];
}

/** A text this short is too likely to show on another sheet's page. */
const SHORTEST = 6;
/** The texts each sheet is looked for by. */
const LOOKED_FOR = 40;

const visual = (lines: readonly DrawnLine[]): DrawnLine[] =>
  [...lines].sort((a, b) => a.rect.top - b.rect.top || a.rect.x0 - b.rect.x0);

/** Each printing sheet's first page, in tab order; null when one cannot be found. A sheet's page shows a text only
 * that sheet holds and none only another holds, since the converter never prints two sheets on one page. */
function firstPages(pages: readonly string[], layout: SheetLayout): number[] | null {
  const counts = new Map<string, number>();
  for (const s of layout.sheets)
    for (const t of new Set(s.texts.map(normal))) counts.set(t, (counts.get(t) ?? 0) + 1);
  const printing = layout.sheets.filter((x) => x.prints);
  const own = printing.map((s) =>
    [...new Set(s.texts.map(normal))]
      .filter((t) => t.length >= SHORTEST && counts.get(t) === 1)
      .slice(0, LOOKED_FOR),
  );
  const out: number[] = [];
  let from = 0;
  for (const [k, mine] of own.entries()) {
    const others = own.filter((_, j) => j !== k).flat();
    const at = pages.findIndex(
      (p, i) => i >= from && mine.some((t) => p.includes(t)) && !others.some((t) => p.includes(t)),
    );
    if (at < 0) return null;
    out.push(at + 1);
    from = at + 1;
  }
  return out;
}

/** Lines that show only #, as a spreadsheet prints a number too wide for its column. */
const hashes = (lines: readonly DrawnLine[]): number =>
  lines.reduce((n, l) => n + l.text.split(/\s+/u).filter((w) => /^#{3,}$/u.test(w)).length, 0);

export function readSheetPages(pages: readonly DrawnPage[], layout: SheetLayout): PagesRead {
  const body = bodyLines(pages, null);
  const texts = body.map((lines) => normal(lines.map((l) => l.text).join("")));
  const firsts = firstPages(texts, layout);
  const printing = layout.sheets.filter((s) => s.prints);
  const sheetOf = (page: number): string | null => {
    if (firsts === null) return null;
    const i = firsts.findLastIndex((f) => f <= page);
    return printing[i]?.name ?? null;
  };
  const legend: PageLegend[] = pages.map((p, i) => {
    const lines = visual(body[i] ?? []);
    const starts =
      firsts === null ? [] : printing.filter((_, k) => firsts[k] === p.page).map((s) => s.name);
    return {
      page: p.page,
      first: lines[0]?.text ?? null,
      last: lines.at(-1)?.text ?? null,
      starts,
      slide: null,
    };
  });
  const notes: LayoutNote[] = [];
  const sheetPages: SheetPages[] = [];
  if (firsts !== null)
    printing.forEach((s, k) => {
      const first = firsts[k] ?? 1;
      const last = (firsts[k + 1] ?? pages.length + 1) - 1;
      const n = last - first + 1;
      const own = pages
        .slice(first - 1, last)
        .map((p) => ({ page: p.page, lines: cellLines(p, body[p.page - 1] ?? []) }));
      sheetPages.push({ ...s, pages: own });
      const where = n === 1 ? `page ${first}` : `pages ${first} to ${last}`;
      notes.push({
        kind: "sheet_pages",
        page: first,
        text: `sheet ${JSON.stringify(s.name)} prints on ${n} ${n === 1 ? "page" : "pages"}, ${where}`,
      });
    });
  body.forEach((lines, i) => {
    const n = hashes(lines);
    if (n === 0) return;
    const sheet = sheetOf(i + 1);
    const on = sheet === null ? "" : ` of sheet ${JSON.stringify(sheet)}`;
    notes.push({
      kind: "hash_cells",
      page: i + 1,
      text: `page ${i + 1}${on}: ${n} ${n === 1 ? "cell prints" : "cells print"} as ###, a number too wide for its column`,
    });
  });
  notes.push(
    ...chartNotes(pages, body, layout.charts, sheetOf),
    ...printNotes(sheetPages),
    ...touchNotes(layout.sheets, body),
  );
  const pageOf = (name: string): number => {
    const k = printing.findIndex((s) => s.name === name);
    return firsts?.[k] ?? 1;
  };
  return {
    legend,
    notes: notes.sort((a, b) => (a.page ?? 0) - (b.page ?? 0)),
    hidden: null,
    pageOf,
  };
}
