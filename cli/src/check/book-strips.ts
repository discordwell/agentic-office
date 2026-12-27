// A long text wrapped in a narrow column on a row of its own, as a script leaves a sheet's title that
// wraps every cell: it stands a word or two to a line, one under another, and takes a screen's height. Its row is not to
// be made that high: the wrap is taken off, the text merged over the table's width, or its column made wider.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { linesWithin } from "@agentic-office/service/core/printing";
import { columnWidth, isFilled, leastLines, lineHeight, shownText } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { cellsOn, listed } from "./book-places.ts";
import { roomier, wrapWithin } from "./book-runs.ts";
import type { BookLook } from "./parts.ts";

/** Lines from which a text is such a strip, and the most words to a line of one. */
const LINES = 5;
const WORDS = 2;
const NAMED = 3;
/** Lines from which a height stored for a row stays high once its text goes on one. */
const HIGH = 2;

export interface Strip {
  readonly cell: CellModel;
  /** The fewest lines a program shows it in. */
  readonly lines: number;
  /** The last column that holds a value. */
  readonly last: number;
}

/** The cells of a sheet whose texts stand so. */
export function stripsOf(model: WorkbookModel, sheet: SheetModel): Strip[] {
  const { used } = sheet;
  if (sheet.state !== "visible" || used === null) return [];
  return sheet.cells.rowNumbers().flatMap((row): Strip[] => {
    // One with a value beside it is a cell of a list, whose column is as wide as the list has it.
    const [cell, ...beside] = sheet.cells.row(row).filter(isFilled);
    if (cell?.input.kind !== "text" || beside.length > 0) return [];
    const { col } = cell.at;
    const align = model.styles.classOf(cell.xf)?.align;
    if (align?.wrap !== true || !["left", "general", null].includes(align.horizontal ?? null)) return [];
    if (sheet.merges.some((m) => row >= m.top && row <= m.bottom && col >= m.left && col <= m.right)) return [];
    const text = shownText(cell, model).shown.trim();
    const words = text.split(/\s+/u).length;
    const lines = text.includes("\n") || words < LINES - 1 ? 0 : leastLines(model, cell.xf, text, columnWidth(sheet, col));
    if (lines < LINES || words / lines > WORDS) return [];
    // In the last column no cell beside it is free: that column has to be wider, where the page has the room.
    return col >= used.right && roomier(model, sheet, [cell.at]) === null ? [] : [{ cell, lines, last: used.right }];
  });
}

const a1 = ({ at }: CellModel): string => formatA1({ top: at.row, bottom: at.row, left: at.col, right: at.col }, null);

/** What gives such texts their width: the wrap off those that go on one line, the others merged over the table's width. */
function widened(model: WorkbookModel, sheet: SheetModel, strips: readonly Strip[]): string {
  const [first] = strips;
  if (first === undefined) return "";
  const { last } = first;
  const cells = strips.map((s) => s.cell.at);
  const width = cells.every((c) => c.col >= last) ? roomier(model, sheet, cells) : null;
  if (width !== null) return `set column ${columnLetters(last)} to width ${width}${cells.some((c) => sheet.rows.get(c.row)?.size != null) ? ", and take the height off their rows" : ""}`;
  const goes = (s: Strip): boolean => linesWithin(model, sheet, s.cell, last)?.lines === 1;
  const [on, over] = [strips.filter(goes), strips.filter((s) => !goes(s))].map((all) => all.map((s) => s.cell)) as [CellModel[], CellModel[]];
  const more = on.length > NAMED ? ` and ${on.length - NAMED} more` : "";
  const names = on.slice(0, NAMED).map(a1);
  const high = on.filter((c) => (sheet.rows.get(c.at.row)?.size ?? 0) >= HIGH * lineHeight(model.styles.classOf(c.xf)?.font.size ?? 11));
  const rows = high.length === 0 ? "" : `, and take the height off ${high.length === 1 ? `row ${String(high[0]?.at.row)}` : "their rows"}, stored for the wrapped text`;
  const off = on.length === 0 ? [] : [`take the wrap off ${more === "" ? listed(names) : `${names.join(", ")}${more}`}, which ${on.length === 1 ? "then runs" : "then run"} on over the empty cells (openpyxl: cell.alignment = Alignment(wrap_text=False))${rows}`];
  return [...off, ...(over.length === 0 ? [] : [wrapWithin(model, sheet, over.map((c) => c.at), last)])].join("; ");
}

/** The sheets' texts that stand so since the change; all of them where no old file is known. */
export function strips({ was, now }: BookLook): Finding[] {
  const old = was === null ? new Map<SheetModel, SheetModel>() : new Map([...sheetsNow(was.model, now.model)].map(([a, b]) => [b, a] as const));
  return now.model.sheets.flatMap((sheet): Finding[] => {
    const before = old.get(sheet);
    const had = new Set(was === null || before === undefined ? [] : stripsOf(was.model, before).map((s) => shownText(s.cell, was.model).shown));
    const all = stripsOf(now.model, sheet).filter((s) => !had.has(shownText(s.cell, now.model).shown));
    const [longest] = all.toSorted((a, b) => b.lines - a.lines);
    if (longest === undefined) return [];
    const one = all.length === 1;
    const fix = widened(now.model, sheet, all);
    return [{
      key: `strip ${sheet.name} ${a1(longest.cell)}`,
      at: cellsOn(sheet.name, all.map((s) => s.cell.at)),
      seen: `${one ? "is a text" : "are texts"} wrapped in a column ${Math.round(columnWidth(sheet, longest.cell.at.col))} wide with empty cells beside ${one ? "it" : "them"}, a word or two to a line: ${one ? "it" : a1(longest.cell)} takes ${longest.lines} lines or more`,
      fix: `${fix.charAt(0).toUpperCase()}${fix.slice(1)}`,
      rank: 1,
    }];
  });
}
