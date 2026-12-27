// The days of a sheet put into a workbook, all of them texts where another of its sheets holds the same days as dates:
// a script that copies a list writes "2026-07-17" for each, which looks like the day and is none.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { formatKind, renderNumber, type CellModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { blocksOf, codeOf } from "./book-columns.ts";
import { cellsOn } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** Days in a column from which on somebody sorts them out by a filter, as nobody does with a dozen; and different ones among them. */
const [LIST, DIFFERENT] = [20, 3];

/** The ways a day of a sheet can come out as text: as the sheet shows it, and as Python prints it. */
function daysOf(model: WorkbookModel, sheet: SheetModel): Set<string> {
  const shown = (n: number, code: string): string[] => {
    const drawn = renderNumber({ kind: "number", n }, code, model.date1904);
    return "shown" in drawn ? [drawn.shown.trim()] : [];
  };
  return new Set(
    sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r)).flatMap((c) => {
      const code = codeOf(model, c);
      if (c.cached?.kind !== "number" || formatKind(code) !== "date") return [];
      const { n } = c.cached;
      return [...shown(n, code), ...shown(n, "yyyy-mm-dd"), ...shown(n, "yyyy-mm-dd hh:mm:ss")];
    }),
  );
}

export function daysAsWords({ was, now }: BookLook): Finding[] {
  if (was === null) return [];
  const kept = [...sheetsNow(was.model, now.model).values()];
  const put = now.model.sheets.filter((s) => !kept.includes(s));
  if (put.length === 0) return [];
  const known = kept.map((s) => ({ name: s.name, days: daysOf(now.model, s) })).filter((k) => k.days.size >= DIFFERENT);
  return put.flatMap((sheet) => {
    const block = blocksOf(sheet);
    // A cell whose format is Text holds one on purpose, as a file for another program does.
    const texts = sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r)).flatMap((cell) => (cell.formula === null && cell.input.kind === "text" && /\d/u.test(cell.input.s) && formatKind(codeOf(now.model, cell)) !== "text" ? [{ cell, words: cell.input.s.trim() }] : []));
    const lists = [...Map.groupBy(texts, ({ cell }) => `${cell.at.col} ${block(cell.at.row).join(":")}`).values()].flatMap((col): { readonly cells: readonly CellModel[]; readonly words: string; readonly from: string }[] => {
      const from = known.find((k) => col.every((t) => k.days.has(t.words)));
      const [first] = col;
      return from === undefined || first === undefined || col.length < LIST || new Set(col.map((t) => t.words)).size < DIFFERENT ? [] : [{ cells: col.map((t) => t.cell), words: first.words, from: from.name }];
    });
    const [first] = lists;
    if (first === undefined) return [];
    return [
      {
        key: `days as words ${sheet.name}`,
        at: cellsOn(sheet.name, lists.flatMap((l) => l.cells.map((c) => c.at))),
        seen: `the days there are texts, "${first.words}", where sheet "${first.from}" holds the same days as dates: a filter by month and a count of those after a day pass them over`,
        fix: "Write them as dates (openpyxl: the cell's own value, or a datetime.date, not a string), in the format of the sheet they come from",
        rank: 2,
      },
    ];
  });
}
