// Texts of a workbook that their rows are too low for, as a program that writes a workbook leaves them: a height set
// for one line over a text of three, large type in a row for small, or a long text in merged cells, which no program
// fits a row to. A line a sheet, with the height that shows each.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { shownText } from "@agentic-office/service/core/regions";
import { lowTexts, type LowText } from "@agentic-office/service/core/sheet-ops";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import { cellsOn, listed } from "./book-places.ts";
import { stripsOf } from "./book-strips.ts";
import type { BookLook } from "./parts.ts";

/** Heights named; past this many the rest are counted. */
const HEIGHTS = 8;

/** What the rows of a sheet hid of its texts before: the lines of each text that showed. */
function hidden(was: WorkbookModel | null, sheet: SheetModel | undefined): ReadonlyMap<string, number> {
  if (was === null || sheet === undefined) return new Map();
  return new Map(lowTexts(was, sheet).map((l) => [shownText(l.cell, was).shown, l.shown]));
}

/** A text as its cell sets it, with its column's width and its row's height. */
function setAs(model: WorkbookModel, sheet: SheetModel, c: CellModel): string {
  const font = model.styles.classOf(c.xf)?.font;
  const [width, height] = [sheet.cols.get(c.at.col)?.size ?? sheet.defaultWidth, sheet.rows.get(c.at.row)?.size ?? 0].map((n) => n.toFixed(1));
  return JSON.stringify([shownText(c, model).shown, font?.name, font?.size, font?.bold, width, height]);
}
/** The texts whose rows a program fitted to them, Excel mostly, by the letters it has; openpyxl writes such a height as one set by hand. */
const fittedBefore = (was: WorkbookModel | null, sheet: SheetModel | undefined): ReadonlySet<string> =>
  new Set(was === null || sheet === undefined ? [] : sheet.cells.rowNumbers().filter((r) => !sheet.heightsByHand.has(r) && sheet.rows.get(r)?.size != null).flatMap((r) => sheet.cells.row(r).map((c) => setAs(was, sheet, c))));

const seenOf = (l: LowText, count: number): string => {
  const one = count === 1;
  const text = one ? "its text" : `the text in ${formatA1({ top: l.cell.at.row, bottom: l.cell.at.row, left: l.cell.at.col, right: l.cell.at.col }, null)}, and not all of those in the ${count === 2 ? "other" : "others"}`;
  if (l.unfitted) return `Excel shows ${l.shown} of the ${l.lines} lines of ${text}, as it fits no row to merged cells`;
  const row = one ? "its row is" : "their rows are";
  const how = l.lines === 1 ? "is cut through" : l.shown === 0 ? `is cut through in its first of ${l.lines} lines` : `shows ${l.shown} of its ${l.lines} lines`;
  return `${row} too low for the text, which ${how}${one ? "" : " in the first"}`;
};

/** The heights to set, rows with one height together: "row 3 45 points high". */
function heights(low: readonly LowText[]): string {
  const rows = new Map<number, number>();
  for (const l of low) rows.set(l.row, Math.max(rows.get(l.row) ?? 0, l.to));
  const by = [...Map.groupBy(rows, ([, to]) => to)].map(([to, on]) => ({ to, on: on.map(([row]) => row) }));
  const said = by.slice(0, HEIGHTS).map(({ to, on }, k) => `${on.length === 1 ? "row" : "rows"} ${on.length > HEIGHTS ? `${on.slice(0, HEIGHTS).join(", ")} and ${on.length - HEIGHTS} more` : listed(on.map(String))} ${to}${k === 0 ? " points high" : ""}`);
  return `${said.join(", ")}${by.length > HEIGHTS ? " and so on" : ""}`;
}

/** The sheets' texts that rows hide since the change, or hide more of; all of them where no old file is known. */
export function lowRows({ was, now }: BookLook): Finding[] {
  const old = was === null ? new Map<SheetModel, SheetModel>() : new Map([...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  return now.model.sheets.flatMap((sheet): Finding[] => {
    if (sheet.state !== "visible") return [];
    const had = hidden(was?.model ?? null, old.get(sheet));
    const fitted = fittedBefore(was?.model ?? null, old.get(sheet));
    // A row is made no higher for a text that is to be wider (book-strips.ts).
    const narrow = new Set(stripsOf(now.model, sheet).map((s) => s.cell));
    const low = lowTexts(now.model, sheet).filter((l) => !narrow.has(l.cell) && !fitted.has(setAs(now.model, sheet, l.cell)) && l.shown < (had.get(shownText(l.cell, now.model).shown) ?? Infinity));
    return [...Map.groupBy(low, (l) => l.unfitted).values()].flatMap((alike): Finding[] => {
      const [first] = alike;
      if (first === undefined) return [];
      const fits = alike.some((l) => sheet.merges.some((m) => m.top === l.cell.at.row && m.left === l.cell.at.col)) ? "" : `, or take the ${alike.length === 1 ? "height" : "heights"} off, so that Excel fits ${alike.length === 1 ? "it" : "them"}`;
      return [
        {
          key: `lowrow ${sheet.name} ${shownText(first.cell, now.model).shown}`,
          at: cellsOn(sheet.name, alike.map((l) => l.cell.at)),
          seen: seenOf(first, alike.length),
          fix: `Make ${heights(alike)}${fits}`,
          rank: 1,
        },
      ];
    });
  });
}
