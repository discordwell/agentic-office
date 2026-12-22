// Words that begin right where the figures left of them end, "35%Every leaver" (core/regions/touching.ts): a step of
// indent sets them in. On a sheet a save makes the save gives it, to the column's header and to its text beside the
// sheet's other tables too, so that the column stays in line; on any other sheet the receipt says the line to write.
import { cutOf, edgeOf, INDENT_STEP, shownText, touchingColumns } from "../../core/regions/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { columnLetters, formatA1, quoteSheet, type Area } from "@agentic-office/types";
import { runsIn } from "./blocks.ts";
import { mapped } from "./changed.ts";
import type { SheetEdit } from "./edits.ts";
import { linesMoved } from "./lines-moved.ts";

/** A column of text that begins where the figures left of it end. */
export interface SetIn {
  readonly col: number;
  /** Its cells to set in, top to bottom, with the empty ones between them on rows that hold other cells. */
  readonly areas: readonly Area[];
  /** The width that keeps each text whole once it is set in; null where its column is wide enough. */
  readonly width: number | null;
}

const holds = (model: WorkbookModel, c: CellModel | undefined): c is CellModel =>
  c !== undefined && shownText(c, model).shown.trim() !== "";
const isText = (model: WorkbookModel, c: CellModel | undefined): c is CellModel =>
  holds(model, c) && edgeOf(c, model) === "left";

/** The text of a column on rows that hold other cells too, as areas: a title or a note alone on its row stays. */
function textAreas(model: WorkbookModel, sheet: SheetModel, col: number, runs: readonly (readonly [number, number])[]): Area[] {
  const areas: Area[] = [];
  for (const [top, bottom] of runs) {
    let open = false;
    for (let row = top; row <= bottom; row++) {
      const c = sheet.cells.get(row, col);
      const beside = sheet.cells.row(row).some((x) => x.at.col !== col && holds(model, x));
      const last = areas.at(-1);
      if (beside && isText(model, c)) {
        if (open && last !== undefined) areas[areas.length - 1] = { ...last, bottom: row };
        else areas.push({ top: row, bottom: row, left: col, right: col });
        open = true;
      } else if (!beside || holds(model, c)) open = false;
    }
  }
  return areas;
}

/** The width that shows whole each text of the areas that a step of indent would cut off; null for none. */
function widthSetIn(model: WorkbookModel, sheet: SheetModel, areas: readonly Area[]): number | null {
  let need = 0;
  for (const a of areas)
    for (let row = a.top; row <= a.bottom; row++) {
      const c = sheet.cells.get(row, a.left);
      if (c === undefined || cutOf(model, sheet, c) !== null) continue;
      need = Math.max(need, cutOf(model, sheet, c, INDENT_STEP)?.need ?? 0);
    }
  return need === 0 ? null : Math.ceil(need);
}

/**
 * Each column of text that, in half or more of the rows of one table of the sheet where both hold something, begins
 * where the figures left of it end.
 */
export function setInColumns(model: WorkbookModel, sheet: SheetModel): SetIn[] {
  if (sheet.kind !== "worksheet") return [];
  const touching = touchingColumns(model, sheet);
  if (touching.length === 0) return [];
  const filled = sheet.cells.rowNumbers().filter((r) => sheet.cells.row(r).some((c) => holds(model, c)));
  const runs = runsIn(filled);
  return touching.flatMap(({ col, rows }) => {
    const most = runs.some(([top, bottom]) => {
      const met = rows.filter((r) => r.row >= top && r.row <= bottom).length;
      let both = 0;
      for (let row = top; met > 0 && row <= bottom; row++)
        if (holds(model, sheet.cells.get(row, col)) && isText(model, sheet.cells.get(row, col + 1))) both++;
      return met > 0 && met * 2 >= both;
    });
    if (!most) return [];
    const areas = textAreas(model, sheet, col + 1, runs);
    return [{ col: col + 1, areas, width: widthSetIn(model, sheet, areas) }];
  });
}

const rangeOf = (a: Area): string => formatA1(a, null);

type Look = Extract<SheetEdit, { kind: "look" }>;

/** The looks that set in the words of a sheet the save made, which no line of format.md asks for. */
export function setInEdits(sheet: string, columns: readonly SetIn[]): Look[] {
  const from = { file: "format.md", lines: [], before: "", after: "indent 1" };
  const look = (target: Look["target"]): Look => ({ kind: "look", sheet, target, from });
  return columns.flatMap((t) => {
    const col = columnLetters(t.col);
    return [
      ...t.areas.map((a) => look({ range: rangeOf(a), indent: 1 })),
      ...(t.width === null ? [] : [look({ range: `${col}1:${col}1`, width: t.width })]),
    ];
  });
}

/** Ranges the receipt names; past this many the rest are counted. */
const NAMED = 4;

/** The receipt's line of the words a save set in on the sheets it made. */
export function setInSaid(ranges: readonly string[]): string {
  const more = ranges.length > NAMED ? ` and ${ranges.length - NAMED} more` : "";
  return `${ranges.slice(0, NAMED).join(", ")}${more} set in a step, \`indent 1\` in format.md, as the words there began right where the figures left of them end`;
}

/** The ranges a sheet's columns are set in on, each with its sheet's name. */
export const setInRanges = (sheet: string, columns: readonly SetIn[]): string[] =>
  columns.flatMap((t) => t.areas.map((a) => `${quoteSheet(sheet)}!${rangeOf(a)}`));

/**
 * The columns of text that begin where the figures left of them end since this save, on sheets that held cells before
 * it, each with the line that sets it in. One that did so before the save is as its author left it.
 */
export function touchingSaid(
  before: WorkbookModel,
  after: WorkbookModel,
  written: readonly SheetEdit[],
): string[] {
  const wrote = new Set(written.flatMap((e) => ("sheet" in e ? [e.sheet] : [])));
  return before.sheets.flatMap((was) => {
    const now = after.sheets.find((s) => s.key === was.key);
    if (now === undefined || !wrote.has(was.name) || was.cells.count === 0) return [];
    const moves = linesMoved(written, was.name);
    const had = new Set(setInColumns(before, was).map((t) => mapped(t.col, "cols", moves)));
    return setInColumns(after, now)
      .filter((t) => !had.has(t.col))
      .map((t) => {
        const lines = t.areas.map((a) => `\`${rangeOf(a)}: indent 1\``).join(", ");
        return `${quoteSheet(now.name)} column ${columnLetters(t.col)} begins right where the figures of column ${columnLetters(t.col - 1)} end, so the two print as one word: write ${lines} under ## ${now.name} in format.md`;
      });
  });
}
